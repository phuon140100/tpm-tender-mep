# -*- coding: utf-8 -*-
"""Các phép kiểm tra hồi quy cho khung-boq + điền-giá (chạy trong Pyodide qua tests/run.mjs).
Mỗi hàm ném AssertionError khi sai. Thêm phép thử MỚI ở đây mỗi khi sửa một lỗi – không xóa phép thử cũ."""
import json
import re
import unicodedata

import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.styles import Font

ERRS = ("#REF!", "#NAME?", "#DIV/0!", "#VALUE!", "#NULL!", "#NUM!")


def _hdr(ws, r, upto=45):
    from openpyxl.utils import get_column_letter
    return {get_column_letter(c): str(ws.cell(r, c).value or "").replace("\n", " ").strip() for c in range(1, upto)}


def check_scan(scan):
    k = {s["sheet"]: s for s in scan["sheets"]}
    assert k["BILL 4.3"]["kind"] == "MEP" and k["BILL 4.3"]["system"] == "E", k["BILL 4.3"]
    assert k["BILL 4.5"]["kind"] == "MEP" and k["BILL 4.5"]["system"] == "P", k["BILL 4.5"]
    assert k["BANG TONG HOP"]["kind"] == "TONG_HOP", k["BANG TONG HOP"]
    assert k["BILL 4.2"]["kind"] in ("KHONG_MEP", "LAN_MEP"), k["BILL 4.2"]
    assert not k["BILL 1"]["frameable"], "Bill chỉ có Đơn giá/Thành tiền phải bị đánh dấu không dựng khung được"
    c = scan["cfg"]
    assert "rate_sheet" not in c, "rate_sheet KHÔNG được có mặc định (bắt buộc hỏi)"
    assert c["factors"] == {"W_RATE": 1.17, "W_PRELIM": 1.03, "NTP": 1.12, "WEC": 1.02, "PRE": 1.05}, c["factors"]
    assert c["delete_sheets"] == [], "không bao giờ tự đề xuất xóa"
    assert c["layout"]["first_data_row"] == 10 and c["layout"]["header_row"] == 7, c["layout"]
    return "scan OK"


def check_frame(path, rate):
    wb = openpyxl.load_workbook(path)
    names = wb.sheetnames
    if rate:
        assert names[-2:] == ["INDEX", "RATE"], names
    else:
        assert names[-1] == "INDEX" and "RATE" not in names, names
    ws = wb["BILL 4.3"]
    H = _hdr(ws, 7)
    # không RATE: bỏ cột Code2_Mat (chốt 15.12.2026) -> Hệ số/FOR SUMIF lùi 1 cột
    # không RATE: bỏ RATE ROW + Code2_Mat -> Code1 AE, Hệ số AF, FOR SUMIF AG:AH
    CODE, FAC, SM, SL, END, NOTE = ("AF", "AH", "AI", "AJ", "AJ", "AL") if rate else ("AE", "AF", "AG", "AH", "AH", "AJ")
    assert H["E"].startswith("KHỐI LƯỢNG") and H["F"] == "KHỐI LƯỢNG WEC", H
    assert H["J"].startswith("THÀNH TIỀN") and H["K"] == "THÀNH TIỀN WEC" and H["L"].startswith("GHI CHÚ"), H
    assert H["N"] == "UNIT RATE SELECTED" and H["P"] == "FROM RATE SHEET", H
    assert H["Y"] == "SUBC1" and H["AA"] == "SUBC2" and H["AC"] == "SUBC3", H
    assert H[CODE] == "Code1_Sys" and H[FAC] == "Code3_SELECT", H
    assert ((H.get("AE") == "RATE ROW") and (H.get("AG") == "Code2_Mat")) == rate, H
    assert rate or not ({"RATE ROW", "Code2_Mat"} & set(H.values())), ("không RATE: không có RATE ROW / Code2_Mat", H)
    assert H[SM] == "FOR SUMIF" and not H.get(L(CI(END) + 1)), ("vùng làm việc phải kết thúc ở cột " + END, H)
    assert ws["X7"].value == "SUPP7", ws["X7"].value          # bỏ "GIÁ TK" (15.12.2026)
    merged = {str(m) for m in ws.merged_cells.ranges}
    for rng in ("N7:O7", "P7:Q7", "Y7:Z7", "AA7:AB7", "AC7:AD7", f"{SM}7:{SL}7"):
        assert rng in merged, (rng, "chưa merge")
    assert ws["R1"].value is None and ws["R2"].value is None, ("đã bỏ ô Hệ số giá TK", ws["R1"].value, ws["R2"].value)
    assert [ws[f"{c}1"].value for c in "NOPQ"] == ["W Rate", "Sub buy", "WEC buy", "Subc_prelim,NC"]
    assert ws.freeze_panes == "A10", ws.freeze_panes
    # giữ nền tiêu đề gốc (form giả lập: vàng FFFF99), vùng in sát form A:L, xem Page Break Preview (chốt 15.12.2026)
    assert ws["C7"].fill.fgColor.rgb.endswith("FFFF99") and ws["E7"].fill.fgColor.rgb.endswith("FFFF99"), ws["C7"].fill.fgColor.rgb
    assert ws["F7"].fill.fgColor.rgb.endswith("FFFF99"), ("cột KL WEC lấy nền cột bên cạnh", ws["F7"].fill.fgColor.rgb)
    pa = ws.print_area if isinstance(ws.print_area, str) else ws.print_area[0]
    assert pa.split("!")[-1].replace("$", "") == "A1:L24", pa
    assert ws.sheet_view.view == "pageBreakPreview", ws.sheet_view.view
    assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0 and ws.sheet_properties.pageSetUpPr.fitToPage
    assert ws["M9"].value in (None, ""), "dấu … ở hàng số cột phải bị bỏ"
    # ghi chú CĐT ngoài form (chốt 15.12.2026): GIỮ tại chỗ (dời theo cột) + giữ định dạng nếu không đụng vùng làm việc;
    # trùng vùng làm việc (cột N:AJ từ hàng tiêu đề trở xuống) -> dời ra sau vùng làm việc, cùng dòng (AL)
    assert ws["N4"].value == "Nhà thầu xin vui lòng lưu ý:" and ws["N4"].font.color.rgb.endswith("0000FF"), (ws["N4"].value, ws["L4"].value)
    assert ws[f"{NOTE}12"].value == "Bổ sung" and ws[f"{NOTE}15"].value == "TCQ-04", (ws[f"{NOTE}12"].value, ws[f"{NOTE}15"].value)
    assert all(ws.cell(r, c).value not in ("Bổ sung", "TCQ-04") for r in range(1, 40) for c in range(14, CI(END) + 1)), "không được nằm trong vùng làm việc"
    # logo (hình) giữ nguyên, dời theo cột chèn: H -> I (chèn KL WEC sau E)
    assert len(ws._images) == 1, ("mất hình ảnh/logo của CĐT", len(ws._images))
    assert ws._images[0].anchor._from.col == 8, ("logo phải dời từ H sang I", ws._images[0].anchor._from.col)
    # sheetView phải hợp lệ với Excel (chốt 14.12.2026): mỗi pane tối đa 1 selection, chỉ pane có thật.
    # Lỗi cũ: form CĐT khóa cả cột+dòng -> openpyxl để lại selection trùng -> Excel "Repaired Records: View", createWorkbook lỗi.
    for w_ in wb.worksheets:
        v = w_.sheet_view
        panes = [s.pane for s in v.selection]
        assert len(panes) == len(set(panes)), (w_.title, "selection trùng pane", panes)
        if v.pane is not None:
            ok = {"bottomLeft"} if not v.pane.xSplit else ({"topRight"} if not v.pane.ySplit else {"topRight", "bottomLeft", "bottomRight"})
            assert set(p for p in panes if p) <= ok, (w_.title, "selection trỏ pane không tồn tại", panes, v.pane.xSplit, v.pane.ySplit)
    # dòng hạng mục: công thức đơn giản; đơn giá Vật tư/Nhân công làm tròn ROUND(…,0) (chốt 14.12.2026)
    r = 12                                                    # Tủ điện tổng MSB
    assert ws[f"G{r}"].value == f"=ROUND(N{r}*$N$2,0)", ws[f"G{r}"].value
    assert ws[f"H{r}"].value == f"=ROUND(O{r}*$N$2,0)", ws[f"H{r}"].value
    assert ws[f"I{r}"].value == f"=G{r}+H{r}" and ws[f"J{r}"].value == f"=E{r}*I{r}" and ws[f"K{r}"].value == f"=F{r}*I{r}"
    assert ws[f"F{r}"].value is None, "KL WEC là ô nhập tay – để trống"
    assert ws[f"{FAC}{r}"].value == f'=IF({CODE}{r}="",NA(),VLOOKUP({CODE}{r},INDEX!$C$5:$M$400,10,0))', ws[f"{FAC}{r}"].value
    # Hệ số: 0.000, canh giữa (chốt 15.12.2026)
    assert ws[f"{FAC}{r}"].number_format == "0.000" and ws[f"{FAC}{r}"].alignment.horizontal == "center", ws[f"{FAC}{r}"].alignment.horizontal
    assert ws[f"{SM}{r}"].value == f"=F{r}*G{r}" and ws[f"{SL}{r}"].value == f"=F{r}*H{r}"
    assert ws[f"P{r}"].font.color.rgb.endswith("0000FF") and ws[f"{CODE}{r}"].font.color.rgb.endswith("0000FF")
    # viền đen vùng làm việc (chốt 15.12.2026 – thay quy tắc 18.11): CHỈ hàng tiêu đề (7–8) + dòng hạng mục (có ĐVT,
    # không phải SUBTOTAL); dòng nhóm/mô tả/trống/tổng phụ KHÔNG kẻ
    n_item = n_plain = 0
    for rr in range(7, 24):
        is_item = rr >= 10 and ws[f"D{rr}"].value not in (None, "") and not ("SUBTOTAL" in str(ws[f"J{rr}"].value).upper())
        want = rr in (7, 8) or is_item
        for c in ("N", "O", "X", "Z", CODE, END):
            cell = ws[f"{c}{rr}"]
            b = cell.border
            inner = type(cell).__name__ == "MergedCell"      # ô phụ của vùng merge: cạnh trái nằm bên trong vùng, không hiển thị
            boxed = (inner or b.left.style == "thin") and b.right.style == "thin" and b.top.style == "thin" and b.bottom.style == "thin"
            if want:
                assert boxed, (c, rr, "thiếu viền dòng hạng mục/tiêu đề")
            else:
                assert not (b.left.style or b.right.style), (c, rr, "dòng không phải hạng mục không được kẻ ô")
        if rr >= 10:
            n_item, n_plain = n_item + is_item, n_plain + (not is_item)
    assert n_item and n_plain, ("bẫy phải có cả dòng hạng mục và dòng nhóm", n_item, n_plain)
    # độ rộng ĐỀU cho mọi cột vùng làm việc + tiêu đề 1 cột không xuống dòng (chốt 15.12.2026)
    wds = {round(ws.column_dimensions[L(i)].width or 0, 2) for i in range(CI("N"), CI(END) + 1)}
    assert len(wds) == 1 and min(wds) >= 14, ("vùng làm việc phải rộng đều", wds)
    assert min(wds) >= len("Code3_SELECT") * 1.2 + 3 and not ws[f"{FAC}7"].alignment.wrap_text, ("Code3_SELECT không được xuống dòng", wds)
    if rate:
        assert ws[f"P{r}"].value.startswith("=INDEX('RATE'!$J:$J,MATCH(AG"), ws[f"P{r}"].value
        assert "MATCH(SUBSTITUTE" in ws[f"AE{r}"].value and '&"|E"' in ws[f"AE{r}"].value
        rt = wb["RATE"]
        codes = {rt.cell(i, 2).value: rt.cell(i, 6).value for i in range(6, rt.max_row + 1) if rt.cell(i, 2).value}
        assert codes.get("Cu/XLPE/PVC/FR 3C-25mm2") == "CABB", codes.get("Cu/XLPE/PVC/FR 3C-25mm2")
        assert codes.get("Hố ga thu nước 600x600") == "MH", codes.get("Hố ga thu nước 600x600")
        assert codes.get("Bệ máy phát điện") == "ECIV", codes.get("Bệ máy phát điện")
        assert list(codes).count("Ống PPR PN10 DN25") == 1, "mô tả trùng phải gộp 1 dòng RATE"
    else:
        assert ws[f"P{r}"].value is None and ws[f"Q{r}"].value is None, "chế độ không RATE: FROM RATE SHEET để trống"
        assert ws["AE15"].value == "CABB", ws["AE15"].value     # Cu/XLPE/PVC/FR 3C-25mm2
        assert wb["BILL 4.5"]["AE14"].value == "MH", wb["BILL 4.5"]["AE14"].value
    # bảng tổng hợp: cột WEC ngay sau THÀNH TIỀN, trước GHI CHÚ; trỏ đúng dòng TỔNG CỘNG kể cả khi CĐT trỏ lệch cột
    th = wb["BANG TONG HOP"]
    assert str(th["E6"].value).startswith("THÀNH TIỀN WEC") and th["F6"].value == "GHI CHÚ", (th["E6"].value, th["F6"].value)
    tot43 = max(i for i in range(10, ws.max_row + 1) if str(ws[f"C{i}"].value or "").upper() == "TỔNG CỘNG")
    assert th["E7"].value == f"='BILL 4.3'!K{tot43}", th["E7"].value
    p = wb["BILL 4.5"]
    tot45 = max(i for i in range(10, p.max_row + 1) if str(p[f"C{i}"].value or "").upper() == "TỔNG CỘNG")
    assert th["E8"].value == f"='BILL 4.5'!K{tot45}", th["E8"].value
    assert th["E10"].value == "=SUM(E7:E9)", th["E10"].value
    # name hỏng đã dọn, name hệ số có
    dn = set(wb.defined_names.keys())
    assert "RAC_HONG" not in dn and {"W_rate", "NTP", "WEC", "PRE"} <= dn and "HS_TK" not in dn, dn
    idx = wb["INDEX"]
    assert idx["P1"].value is None and idx["P2"].value is None, "INDEX không còn ô Hệ số giá TK"
    return "frame OK (rate=%s)" % rate


def errors_in(path, allow_na_rows=None):
    """Liệt kê ô lỗi sau khi LibreOffice tính lại. #N/A chỉ cho phép ở dòng chưa gán mã (có chủ đích)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    bad = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip() in ERRS:
                    bad.append(f"{ws.title}!{c.coordinate}={c.value}")
    return bad


def fill_prices(src, dst, rate):
    """Điền giá GIẢ để thử chuỗi công thức (như Bước 4.2 của skill)."""
    wb = openpyxl.load_workbook(src)
    for name in ("BILL 4.3", "BILL 4.5"):
        ws = wb[name]
        for r in range(10, ws.max_row + 1):
            if ws[f"D{r}"].value and not str(ws[f"C{r}"].value or "").lower().startswith("vật tư phụ"):
                ws[f"F{r}"] = 10                          # KL WEC
                if not rate:
                    ws[f"R{r}"], ws[f"S{r}"], ws[f"T{r}"] = 100 + r, 300 + r, 300 + r   # SUPP1..3: S và T bằng nhau -> chọn S (trái nhất)
                    ws[f"Z{r}"] = 50                       # SUBC1 LABOR
    if rate:
        rt = wb["RATE"]
        for r in range(6, rt.max_row + 1):
            if rt.cell(r, 2).value:
                rt.cell(r, 10).value, rt.cell(r, 11).value = 1000, 200
    wb.save(dst)


def check_reconcile(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    idx = wb["INDEX"]
    row = next(r for r in range(1, idx.max_row + 1) if "Tổng theo mã − Tổng Bill" in str(idx.cell(r, 2).value or ""))
    v = idx.cell(row, 3).value
    assert isinstance(v, (int, float)) and abs(v) < 1e-6, ("Đối soát INDEX phải = 0", v)
    th = wb["BANG TONG HOP"]
    s = sum((th[f"E{r}"].value or 0) for r in (7, 8, 9))
    assert abs((th["E10"].value or 0) - s) < 1e-6 and s > 0, (th["E10"].value, s)
    return "reconcile OK (%s)" % v


def grids(path_f, path_v, sheet):
    import chon_gia
    wf = openpyxl.load_workbook(path_f)
    wv = openpyxl.load_workbook(path_v, data_only=True)
    return chon_gia.OpenpyxlGrid(wf[sheet], wv[sheet]), wf, wv


def snapshot_of(wf, wv, sheet, upto_col=40):
    """Mô phỏng dữ liệu add-in gửi sang (values + formulas như Office.js)."""
    ws_f, ws_v = wf[sheet], wv[sheet]
    vals, forms = [], []
    for r in range(1, ws_f.max_row + 1):
        rv, rf = [], []
        for c in range(1, upto_col + 1):
            f = ws_f.cell(r, c).value
            v = ws_v.cell(r, c).value
            rv.append("" if v is None else v)
            rf.append(f if isinstance(f, str) and f.startswith("=") else ("" if f is None else f))
        vals.append(rv)
        forms.append(rf)
    return {"name": sheet, "values": vals, "formulas": forms}


def check_plan(path_f, path_v):
    import chon_gia
    g, wf, wv = grids(path_f, path_v, "BILL 4.3")
    p = chon_gia.plan_sheet(g)
    assert p["ok"], p["info"]
    assert p["cols"]["P"] == "P" and p["cols"]["Q"] == "Q" and p["cols"]["N"] == "N" and p["cols"]["qtyw"] == "F" and p["cols"]["SUBC1_LAB"] == "Z", p["cols"]
    assert p["cols"]["SUPP"] == "R:X", p["cols"]
    w = {x["addr"]: x["formula"] for x in p["writes"]}
    assert w["P12"] == "=S12", ("giá cao nhất S=T, phải lấy ô trái nhất S", w.get("P12"))
    assert w["Q12"] == "=Z12", w.get("Q12")
    assert not any(x["formula"].upper().startswith(("=MAX", "=ROUND")) for x in p["writes"])
    vtp = {v["row"]: v for v in p["vtp"]}
    # BILL 4.3: dòng 18 "Vật tư phụ kiện" thuộc nhóm A.2 (tiêu đề dòng 14) -> 15:17 ; dòng 23 "Vật tư phụ" thuộc nhóm B (dòng 20) -> 21:22
    assert vtp[18]["P"] == "=SUMPRODUCT(F15:F17,N15:N17)*5%", vtp[18]
    assert vtp[18]["Q"] == "=P18*25%", vtp[18]
    assert vtp[23]["P"] == "=SUMPRODUCT(F21:F22,N21:N22)*5%", vtp[23]
    assert "S18" not in w and "R18" not in w
    # tương đương với đường add-in (SnapshotGrid)
    snap = json.loads(chon_gia.plan_snapshot_json({"sheets": [snapshot_of(wf, wv, "BILL 4.3")]}))["sheets"][0]
    assert {x["addr"]: x["formula"] for x in snap["writes"]} == w, "SnapshotGrid (add-in) phải cho kết quả y hệt OpenpyxlGrid (skill)"
    return "plan OK (%d ô ghi, %d vật tư phụ)" % (len(p["writes"]), len(p["vtp"]))


def check_plan_conflicts(path_f, path_v):
    """Chế độ RATE: P/Q là công thức INDEX(RATE…) -> khác mẫu -> phải vào 'cần hỏi', KHÔNG tự ghi đè."""
    import chon_gia
    g, _, _ = grids(path_f, path_v, "BILL 4.3")
    p = chon_gia.plan_sheet(g)
    assert not any(x["addr"].startswith(("P", "Q")) and x["kind"] in ("P", "Q") for x in p["writes"]), p["writes"][:3]
    assert any(c["addr"] == "Q12" for c in p["conflicts"]), "Q12 có công thức RATE phải cần hỏi"
    return "conflicts OK (%d ô cần hỏi)" % len(p["conflicts"])


def apply_plan(path_f, path_v, out):
    import chon_gia
    wf = openpyxl.load_workbook(path_f)
    wv = openpyxl.load_workbook(path_v, data_only=True)
    for name in ("BILL 4.3", "BILL 4.5"):
        p = chon_gia.plan_sheet(chon_gia.OpenpyxlGrid(wf[name], wv[name]))
        for x in p["writes"]:
            c = wf[name][x["addr"]]
            c.value = x["formula"]
            c.font = Font(name=c.font.name, size=c.font.size, color=chon_gia.BLUE)
    wf.save(out)


def check_scan_en(scan):
    """Form tiếng Anh (bẫy từ BOQ thật 14.12.2026)."""
    S = {s["sheet"]: s for s in scan["sheets"]}
    assert S["Summary"]["kind"] == "TONG_HOP", ("Summary phải là sheet tổng hợp", S["Summary"]["kind"])
    assert S["Preamble"]["kind"] == "KHAC", ("Preamble chỉ chép tiêu đề =Summary!… – không phải tổng hợp", S["Preamble"]["kind"])
    assert (S["03. Telecom"]["kind"], S["03. Telecom"]["system"]) == ("MEP", "ELV"), S["03. Telecom"]
    assert (S["04. P&D"]["kind"], S["04. P&D"]["system"]) == ("MEP", "P"), S["04. P&D"]
    for n in ("03. Telecom", "04. P&D"):
        c = S[n]["cols"]
        assert c["qty"] == "I", (n, "KL phải là cột TỔNG (I), không phải khu đầu tiên D", c)
        assert (c["mat"], c["lab"], c["tot"], c["amt"], c["note"], c.get("stt")) == ("J", "K", "L", "M", "P", "A"), (n, c)
        assert S[n]["first_data_row"] == 12, (n, "dòng dữ liệu đầu phải bỏ qua hàng tiêu đề phụ MATERIAL/LABOUR", S[n]["first_data_row"])
        assert S[n]["qty_parts"] == ["D", "E", "F", "G", "H"], S[n]["qty_parts"]
        assert S[n]["frameable"], n
    return "scan form tiếng Anh OK (Summary/Preamble, Telecom=ELV, P&D=P, KL=cột tổng I, bỏ hàng tiêu đề phụ)"


def check_frame_en(path, warns):
    wb = openpyxl.load_workbook(path)
    ws = wb["03. Telecom"]
    # sau chèn KL WEC (J) + Thành tiền WEC (O): RATE K:M, AMOUNT N
    h = lambda a: " ".join(str(ws[a].value or "").split())
    assert h("J10") == "KHỐI LƯỢNG WEC" and h("O10") == "THÀNH TIỀN WEC", (ws["J10"].value, ws["O10"].value)
    assert ws["I15"].value == "=sum(D15:H15)", ("KL tổng theo khu giữ nguyên", ws["I15"].value)
    assert ws["K15"].value.startswith("=ROUND(") and ws["L15"].value.startswith("=ROUND("), (ws["K15"].value, ws["L15"].value)
    assert ws["O21"].value == "=SUBTOTAL(9,O12:O20)", ("TỔNG WEC phải cộng đủ vùng", ws["O21"].value)
    assert ws["N21"].value == "=SUBTOTAL(9,N16:N20)", ("ô tổng CĐT giữ nguyên", ws["N21"].value)
    assert any("BỎ SÓT 1 dòng" in w and "03. Telecom" in w for w in warns), ("phải cảnh báo tổng CĐT bỏ sót dòng 15", warns)
    assert not any("04. P&D" in w and "BỎ SÓT" in w for w in warns), warns
    assert not any("không tìm thấy dòng TỔNG CỘNG" in w for w in warns), ("phải nhận 'TOTAL OF … (EXCL. VAT)'", warns)
    # form KHÔNG có vùng in (xuất từ Google Sheets): vùng in = A1 → cột GHI CHÚ (R sau chèn), tới dòng TỔNG; workspace ngoài vùng in
    pa = ws.print_area if isinstance(ws.print_area, str) else (ws.print_area or [""])[0]
    assert (pa or "").split("!")[-1].replace("$", "") == "A1:R21", pa
    assert ws.sheet_view.view == "pageBreakPreview", ws.sheet_view.view
    for w_ in wb.worksheets:
        panes = [s.pane for s in w_.sheet_view.selection]
        assert len(panes) == len(set(panes)), (w_.title, panes)
    return "khung form tiếng Anh OK (KL WEC sau cột tổng, ROUND G/H, tổng WEC đủ vùng, cảnh báo CĐT bỏ sót dòng)"


def check_after_choose(path_v):
    wb = openpyxl.load_workbook(path_v, data_only=True)
    ws = wb["BILL 4.3"]
    assert ws["P12"].value == 312 and ws["Q12"].value == 50, (ws["P12"].value, ws["Q12"].value)
    # N = P * hệ số (mã TỦ ĐIỆN hệ số WEC = 1.02) ; G = ROUND(N * W_rate(1.17*1.03), 0) (chốt 14.12.2026)
    assert abs(ws["N12"].value - 312 * 1.02) < 1e-6, ws["N12"].value
    assert ws["G12"].value == round(312 * 1.02 * 1.17 * 1.03), ws["G12"].value
    assert ws["H12"].value == round(ws["O12"].value * 1.17 * 1.03), (ws["H12"].value, ws["O12"].value)
    assert ws["I12"].value == ws["G12"].value + ws["H12"].value
    exp = sum((ws[f"F{r}"].value or 0) * (ws[f"N{r}"].value or 0) for r in range(15, 18)) * 0.05
    assert abs(ws["P18"].value - exp) < 1e-6, (ws["P18"].value, exp)
    return "chọn giá + chuỗi hệ số OK"


def check_scan_multi(scan):
    """Sheet gộp nhiều hệ: nhận MEP/AUTO, tiêu đề 2 hàng song ngữ, KL nhà thầu có sẵn, cột Vận chuyển (chốt 15.12.2026)."""
    S = {s["sheet"]: s for s in scan["sheets"]}
    m = S["B5 MEP"]
    assert m["kind"] == "MEP" and m["system"] == "AUTO" and m["frameable"], (m["kind"], m["system"], m["frameable"])
    assert m["header_row"] == 9 and m["first_data_row"] == 11, (m["header_row"], m["first_data_row"])
    want = {"stt": "B", "desc": "C", "desc2": "D", "unit": "E", "qty": "F", "qtyw": "G", "mat": "H", "lab": "I", "trans": "J", "tot": "K", "amt": "L", "note": "M"}
    assert all(m["cols"].get(k) == v for k, v in want.items()), m["cols"]
    assert S["Summary"]["kind"] == "TONG_HOP" and S["B2 Structure"]["kind"] != "MEP", (S["Summary"]["kind"], S["B2 Structure"]["kind"])
    e6 = S["B6 Land&Ext"]                                    # sheet hạ tầng có mục MEP bên trong -> PART
    assert e6["kind"] == "LAN_MEP" and e6["system"] == "PART" and "STORM DRAINAGE" in e6["reason"], (e6["kind"], e6["system"], e6["reason"])
    # tiêu đề chung "HỆ THỐNG CƠ ĐIỆN" + tên sheet "B10.3.2-ELV" -> ELV (lỗi cũ: thành E vì chữ "điện") – chốt 15.12.2026
    ev = S["B10.3.2-ELV"]
    assert ev["kind"] == "MEP" and ev["system"] == "ELV", (ev["kind"], ev["system"])
    return "scan form nhiều hệ OK (MEP/AUTO, tiêu đề 2 hàng hàng 9–10, KL nhà thầu G, Vận chuyển J, mô tả C+D)"


def check_frame_waste(path):
    """Form Đơn giá VT|NC|HAO HỤT|TỔNG + Thành tiền VT|NC|HAO HỤT|TỔNG (sau khi chèn KL WEC ở E):
    đơn giá F..I, thành tiền J..M, THÀNH TIỀN WEC chèn sau cột TỔNG thành tiền (N); Tổng đơn giá cộng cả hao hụt;
    không công thức nào trong vùng thành tiền trỏ ngược thành vòng; CONCAT có _xlfn."""
    wb = openpyxl.load_workbook(path)
    ws = wb["EL"]
    assert "WEC" in str(ws["E6"].value) and "WEC" in str(ws["N6"].value), (ws["E6"].value, ws["N6"].value)
    r = next(rr for rr in range(9, 30) if str(ws[f"B{rr}"].value).startswith("Cáp 3C-70mm2"))
    assert str(ws[f"F{r}"].value).startswith("=ROUND(") and str(ws[f"G{r}"].value).startswith("=ROUND("), (ws[f"F{r}"].value, ws[f"G{r}"].value)
    assert ws[f"I{r}"].value == f"=F{r}+G{r}+H{r}", ("Tổng đơn giá phải cộng VT+NC+Hao hụt", ws[f"I{r}"].value)
    assert ws[f"M{r}"].value == f"=D{r}*I{r}" and ws[f"N{r}"].value == f"=E{r}*I{r}", (ws[f"M{r}"].value, ws[f"N{r}"].value)
    for c in "JKL":                                          # thành tiền VT/NC/HH của CĐT giữ nguyên, trỏ đơn giá
        assert re.fullmatch(rf"=\+\$D{r}\*[FGH]{r}", str(ws[f"{c}{r}"].value)), (c, ws[f"{c}{r}"].value)
    assert str(ws[f"A{r}"].value).startswith("=_xlfn.CONCAT("), ws[f"A{r}"].value
    return "form Đơn giá/Thành tiền 4 cột (có Hao hụt) OK: đơn giá F–I, thành tiền tổng M, WEC N, không vòng"


def check_autocode_ver01():
    """Luật gán mã chốt 15.12.2026 theo khung làm giá chính thức (MIS VER 01) – mô tả giả lập, không phải số liệu dự án."""
    from autocode import suggest as S
    from codelib import LIB as LIB_
    cases = [
        # (hệ, mô tả, ngữ cảnh gần nhất trước, mục chữ, mã mong đợi)
        ("E", "1x3C-240 mm2 Cu/XLPE/DSTA/PVC-24kV", [], "", "MVCAB"),
        ("E", "4Cx10mm2 Cu/XLPE/DSTA/PVC", [], "", "CABS"),                      # DSTA hạ thế vẫn là cáp thường
        ("E", "Máy biến áp phân phối 1600kVA 22KV/0.4KV loại khô", [], "", "TRANS"),
        ("E", "TỦ MVSB-EVN-TH (RMU 1)", [], "", "MVPANEL"),
        ("E", "Kiosk compact substation enclosure", [], "", "MVKIOS"),
        ("E", "Vật tư phụ và tất cả các phụ kiện cần thiết", ["Cáp trung thế đến máy biến áp"], "", "MVSUB"),
        ("E", "Chi phí khác", ["Cáp từ máy phát"], "MÁY PHÁT ĐIỆN & HỆ THỐNG PHỤ TRỢ", "GEN"),
        ("E", "Hệ thống cấp dầu bao gồm bồn dầu ngầm, bơm và phụ kiện cần thiết", [], "", "GEN"),
        ("E", "Trang bị cảm biến chuyển động tắt đèn", [], "YÊU CẦU LEED", "LEED"),
        ("E", "Cung cấp hai trạm sạc xe điện / Provide two EV charging stations", [], "YÊU CẦU LEED", "EVC"),
        ("E", "Hố ga điển hình loại MH-E1", [], "", "ECIV"),
        ("E", "Móng trụ đèn 400x400x1500", [], "", "ECIV"),
        ("E", "Mối hàn hóa nhiệt / Exothermic weld", [], "", "EAR"),
        ("E", "Duct bank hoặc ống lồng bê tông cốt thép", [], "", "CONDGI"),   # gộp ESTK vào CONDGI (người dùng chốt 15.12.2026)
        ("E", "MCCP-XLNT-GF", [], "", "DB"),
        ("ELV", "Bảng phối dây mạng 24 cổng UTP / Patch Panel 24 Port UTP", [], "", "TEL"),
        ("ELV", "Bộ chuyển mạch PoE 24 cổng UTP / Switch PoE 24 Port", [], "", "TEL"),
        ("ELV", "Cáp HDMI / HDMI Cable", [], "", "CABE"),
        ("ELV", "Ổ cắm HDMI gắn tường", [], "", "TEL"),
        ("ELV", "Đầu dò nhiệt độ ống gió / Duct Air Temperature", [], "", "BMS"),
        ("ELV", "Bộ chia 2 đường / 2 Ways Splitter", [], "", "IBS"),
        ("P", "PPR - PN10 - DN25", [], "", "PPRP"),
        ("P", "Bơm chìm nước thải SP-01, Q=11m3/h, H=7m kèm cụm van, nối mềm và tất cả phụ kiện cần thiết", [], "", "PPUMP"),
        ("P", "SP-11/12-BF, Q = 18m³/h, H = 10m kèm cụm van", [], "", "PPUMP"),
        ("P", "Cung cấp lắp đặt hoàn thiện hệ thống hồ bơi, bao gồm bơm lọc tuần hoàn", [], "", "SWIMMING"),
        ("P", "Chụp thông hơi DN50 / Vent cap DN50", [], "", "VCOWL"),   # người dùng chốt 16.12.2026: chụp thông hơi = VCOWL (trước FDRD)
        ("P", "Van điện từ 2\"", ["HỆ THỐNG TƯỚI CỎ"], "HỆ THỐNG TƯỚI CỎ / IRRIGATION SYSTEM", "IRRIGATION"),
        ("P", "Bơm tưới cỏ IP-01", ["HỆ THỐNG TƯỚI CỎ"], "HỆ THỐNG TƯỚI CỎ / IRRIGATION SYSTEM", "PPUMP"),
        ("P", "Water supply infrastructure connection cost", [], "", "PFEE"),
        ("MVAC", "FAL 2000x500 kèm lưới chắn côn trùng", [], "", "LOUV"),   # mã LOUVER đổi tên LOUV (người dùng 16.12.2026)
        ("MVAC", "EAL 250x250", [], "", "LOUV"),   # người dùng chốt 16.12.2026: louver gió thải (EAL) = LOUV (trước AIRG)
        ("MVAC", "ODU-1F-01, 123kW", ["CỤM AHU 1.1"], "", "AHU"),
        ("MVAC", "ODU-01-BF, 168 kW", ["CỤM FCU 1"], "", "FCU"),
        ("MVAC", "ODU-01-PAU.01-CT-4F-A, 90kW", ["CỤM PAU 3.1"], "", "PAU"),
        ("MVAC", "Bộ điều khiển trung tâm bao gồm lập trình", [], "", "MEQUIP"),
        ("MVAC", "0.58mm", ["Đường ống gió - AHU"], "", "DUCT"),
        ("MVAC", "0.58mm", ["Đường ống gió - inox 304"], "", "MINOX"),
        ("MVAC", "Chi phí điền gas bổ sung", [], "", "TCM"),
        ("MVAC", "SEAF-02-TF, 6900L/S@300Pa", [], "", "FANEI"),   # chủ repo đổi SMFAN -> FANEI (15.12.2026)
        ("MVAC", "Hệ thống thoát nước ngưng từ AHU", [], "", "CONP"),
        ("F", "Q1 = 40 (l/s), H1= 700 (kPa)", ["Bơm điện chữa cháy "], "", "FPUMP"),
        ("F", "Họng tiếp nước / Fire Department Connection", [], "", "FEQUIP"),
        ("F", "Cáp tín hiệu 1x2C-1.5mm² CU/PVC/FR", [], "", "CABF"),
        ("F", "Tủ điện thoại cứu hỏa kèm điện thoại", [], "", "FA"),
        ("F", "Bình giãn nở 200L / Expansion tank", [], "", "FPUMP"),
        ("F", "Hố van xả cặn / Drain valve chamber", [], "", "FCIV"),
        ("F", "Hộp van xả cặn / Drain valve box", [], "", "FVAL"),
        ("F", "Ống HDPE PN16 - DN150", [], "", "HDPEP"),
    ]
    # Mã người dùng chốt 15.12.2026 (ưu tiên cao nhất)
    cases += [
        ("E", "Công Tắc 1 Chiều - 2 Hạt / 2 Gang - 1 Way Lighting Switch", [], "", "SSSO"),
        ("MVAC", "Công tắc điều khiển quạt", [], "", "SSSO"),
        ("E", "Công tác đào lấp đất / Excavation and backfilling", [], "", "DDE"),   # "công TÁC" không phải công tắc
        ("P", "Công tắc áp suất / Pressure Switch", [], "", "PVAL"),
        ("ELV", "Switch 24 Port UTP", [], "", "TEL"),                                # switch mạng giữ TEL
        ("ELV", "Cáp nguồn 3x2.5mm2 cho camera", [], "", "CABE"),
        ("ELV", "Cáp quang Singlemode 8 Core", [], "", "CABE"),
        ("ELV", "Thang cáp ELV 400x100", [], "", "TRAY"),
        ("P", "SP-11/12-BF, Q = 18m³/h, H = 10m", ["Bơm nước thải"], "", "PPUMP"),
        ("MIX", "Bơm chìm nước thải SP-01, Q=1m3/h", ["HỆ THỐNG CHỮA CHÁY"], "", "PPUMP"),
        ("P", "Cụm Bơm EFP-01,02, Q= 30L/s, H=500 kPA", ["Bơm chữa cháy"], "", "FPUMP"),
        ("F", "FP-01; 02 - Electrical Fire Pump for sprinkler/hose reel system", [], "", "FPUMP"),
        ("F", "JP-01 Jockey pump Q=4m3/h", [], "", "FPUMP"),
        ("MVAC", "EAF-01-BF, 927L/S@200Pa", [], "", "FAN"),
        ("MVAC", "Quạt hút khói SEF-01, chịu nhiệt 300°C", [], "", "FANEI"),
        ("MVAC", "PAF-01-BF, 6200L/S@400Pa", [], "", "FANEI"),
        ("F", "EAF-BOH-GF-PUM-01; Axial fan", [], "", "FAN"),                       # quạt thông gió ở sheet PCCC
        ("E", "MCCP-SEAF-TF", [], "", "DB"),                                         # tủ quạt vẫn là tủ điện
        ("P", "Van cổng DN100", ["HỆ THỐNG CẤP NƯỚC CHỮA CHÁY"], "", "FVAL"),
        ("F", "Van xả khí kèm van chặn / Air Release Valve", ["Đường ống chữa cháy vách tường"], "", "FVAL"),
        ("P", "Van cổng DN100", ["HỆ THỐNG CẤP NƯỚC SINH HOẠT"], "", "PVAL"),
        ("MVAC", "Van PICV DN25 kèm bộ điều khiển", [], "", "PICVVAL"),
        # (15.12.2026) lỗi v1.0.28 thấy ở khung nộp dự án thứ hai: luật mới chỉ áp cho dòng BẮT ĐẦU bằng thiết bị đó
        ("F", "Van cổng kèm công tắc giám sát DN250", [], "", "FVAL"),
        ("E", "Vật tư phụ lắp đặt công tắc, ổ cắm", [], "", "SUBE"),
        ("E", "Bộ dimmer 2 quạt trần lắp âm tường ( 2 dimmer + giang 2 lỗ + đế âm )", [], "", "SSSO"),
        ("F", "Module điều khiển quạt hút khói 2in/2out (tích hợp cách ly)", [], "", "FA"),
        ("F", "Module giám sát bơm 2in/2out (tích hợp cách ly)", [], "", "FA"),
        ("ELV", "Đầu ghi hình camera IP, 64 kênh: - Đầu ghi hình camera IP, 4K 64 kênh, hỗ trợ cấp nguồn, cáp mạng",
         ["HỆ THỐNG CAMERA QUAN SÁT"], "", "CCTV"),
        ("ELV", "Hộp nối dây điện nguồn (PVC: 185 x 185 x 80) + Domino 6 cực - 40A", [], "", "ELVCONDPVC"),
        ("ELV", "Switch truy cập, loại 08 port RJ45 10/100 Mbps - 2 SFP 1GE, cấp nguồn PoE, cáp", [], "", "TEL"),
        ("P", "Chi phí hoàn thiện toàn bộ hệ thống xử lý nước thải: bao gồm bơm, bể", [], "HỆ THỐNG XỬ LÍ NƯỚC THẢI", "WTS"),
        ("P", "Chi phí quan trắc online", [], "HỆ THỐNG XỬ LÍ NƯỚC THẢI", "WTS"),
        ("E", "Chi phí thỏa thuận đấu nối điện", [], "", "MVFEE"),
        ("ELV", "Tủ Rack 42U (C: 42U x R: 600 xS: 800) bao gồm 2 thanh cấp nguồn 6 lỗ cắm đa năng, 4 quạt làm mát.",
         ["HỆ THỐNG CAMERA QUAN SÁT"], "", "TEL"),
        ("ELV", "Đầu ghi hình camera IP 64 kênh, 2 ổ cứng, ổ cắm nguồn 220V", ["HỆ THỐNG CAMERA QUAN SÁT"], "", "CCTV"),
        ("ELV", "Ổ cắm điện đôi 3 chấu cho thiết bị", [], "", "SSSO"),
        ("F", "Drain valve set / test & drain for sprinkler zones DN50", [], "", "FVAL"),
        ("F", "Đầu phun sprinkler quay xuống 68°C", [], "", "SPK"),
        ("MIX", "Lỗ thoát nước hông WH", ["HỆ THỐNG CẤP THOÁT NƯỚC CẢNH QUAN"], "", "FDRD"),
        ("P", "Hệ thống tưới", ["HỆ THỐNG CẤP THOÁT NƯỚC CẢNH QUAN"], "", "IRRIGATION"),
        ("P", "Chi phí cung cấp, lắp đặt và hoàn thiện toàn bộ hệ thống hồ bơi, bao gồm phụ kiện cần thiết", [], "", "SWIMMING"),
    ]
    # (15.12.2026) chữ có dấu TÁCH RỜI (NFD – file xuất Google Sheets) phải cho CÙNG mã như chữ dựng sẵn (NFC): mọi trường
    # hợp ở trên chạy lại ở dạng NFD; thêm tủ điện chỉ nhận ra nhờ tiêu đề "TỦ ĐIỆN" (trước đây ra GEN/EAR theo tiêu đề cũ)
    # 17 mục người dùng DUYỆT 15.12.2026 (đối chiếu khung alias TGI; mục 7 "GI D20" = CONDGI theo người dùng)
    cases += [
        ("F", "Đầu dò nhiệt gia tăng - loại cổ điển", ["Thiết bị báo cháy"], "Thiết bị báo cháy", "FA"),
        ("F", "Đầu Dò Khói Lắp Dưới Trần - Loại Địa Chỉ", ["Thiết bị báo cháy"], "Thiết bị báo cháy", "FA"),
        ("E", "Bồn dầu DO 1000L cho máy phát", ["HỆ THỐNG MÁY PHÁT ĐIỆN DỰ PHÒNG"], "", "GEN"),          # dầu DO vẫn GEN
        ("E", "3C-70mm2 Cu/XLPE/PVC/DSTA/PVC-24KV (từ MVSG.A đến MVSG.C)", ["ĐƯỜNG DÂY TRUNG THẾ 24kV"], "HỆ THỐNG TRUNG THẾ", "MVCAB"),
        ("E", "Đào và tái lắp đường đất", ["ĐƯỜNG DÂY TRUNG THẾ 24kV"], "HỆ THỐNG TRUNG THẾ", "DDE"),
        ("E", "Chuyển hướng Elbow 2000A", ["AL-2000A 3P+N+E - Từ MBA đến MSB", "HỆ THỐNG THANH DẪN (BUSWAY)"], "", "BUSWAY"),
        ("E", "Thanh nối linh động Flexible link 2000A", ["AL-2000A 3P+N+E", "HỆ THỐNG THANH DẪN (BUSWAY)"], "", "BUSWAY"),
        ("E", "Giá đỡ nằm ngang Horizone hanger 2000A", ["AL-2000A 3P+N+E - Từ MFD", "AL-2000A - Từ MBA", "HỆ THỐNG THANH DẪN (BUSWAY)"], "", "BUSWAY"),
        ("E", "Đấu nối với tủ điện", ["Busway 1600A", "HỆ THỐNG BUSWAY"], "", "DB"),                    # tủ trong mục busway vẫn DB
        ("E", "SEAF.B.2", ["HỆ THỐNG TỦ ĐIỆN HẠ THẾ"], "HỆ THỐNG TỦ ĐIỆN HẠ THẾ", "DB"),
        ("E", "Thanh nối đất các tủ rack ELV", ["Hệ thống tiếp địa an toàn điện nhẹ"], "", "EAR"),
        ("E", "GI D20", ["Ống luồn cáp", "Cấp Nguồn Thiết Bị"], "", "CONDGI"),
        ("ELV", "Wifi Controller", ["HỆ THỐNG ĐIỆN THOẠI, MẠNG DỮ LIỆU"], "", "TEL"),
        ("F", "Ống ghen cứng chống cháy luồn dây D20", ["Ống ghen, dây tín hiệu", "Thiết bị báo cháy"], "", "FCONDPVC"),
        ("P", "Bệ quán tính", ["Bơm tăng áp", "Phòng bơm tầng hầm"], "", "PCIV"),
        ("P", "Bồn INOX 3m3", ["Cụm Bồn INOX 3m3", "Mặt bằng chung"], "", "TANK"),
        ("P", "Thử áp hệ thống", ["CHI PHÍ KHÁC", "Ống uPVC PN9"], "", "TCP"),
        ("MVAC", "Thử kín ống đồng", ["Vật tư khác", "Phần điều khiển"], "", "TCM"),
        ("MVAC", "Ø6.4/Ø12.7 kèm cách nhiệt", ["Ống đồng", "Ống đồng và ống nước ngưng"], "", "COPP"),
        ("MVAC", "Ống uPVC DN27 thoát nước ngưng, kèm cách nhiệt", ["Ống nước ngưng", "Ống đồng"], "", "CONP"),
        ("MVAC", "Nối mềm cho quạt (Loại chống cháy )", ["Quạt thông gió, hút khói, tạo áp"], "", "FDUCT"),
        ("MVAC", "Quạt hút WC EAF-01 kèm ống gió mềm", ["HỆ THỐNG THÔNG GIÓ"], "", "FAN"),              # quạt kèm ống mềm vẫn FAN
        ("MVAC", "1800x500", ["Van chặn lửa có động cơ (MFD) EI90", "Van gió một chiều (NRD)"], "", "MFD"),
        ("MVAC", "Ống gió dày 0.75mm", ["Loại chống cháy EI60", "Ống gió thải (EAD)"], "", "DUCTEI"),
        ("MVAC", "Ống gió dày 0.75mm", ["Loại thường, không chống cháy", "Loại chống cháy EI30"], "", "DUCT"),
    ]
    cases += [   # người dùng duyệt 15.12.2026 (alias TLDA)
        ("P", "Cầu thu nước mưa DN80", ["Phần thoát nước mưa"], "", "FDRD"),
        ("E", "Lắp đặt đế âm đơn hình chữ nhật", ["Phần cấp điện + TTLL"], "", "SSSO"),   # đế âm = phụ kiện công tắc, ổ cắm
        ("E", "Cát lấp hệ thống MEP chờ", ["Công tác khác", "Phần cấp điện + TTLL"], "", "DDE"),   # "công tác" ≠ công tắc (không ra SSSO); cát lấp = mã đào đất theo hệ
        ("E", "Công tắc đơn 1 chiều", ["Công tác lắp đặt thiết bị"], "", "SSSO"),
        # giữ dấu khi so luật: công tắc ≠ công tác, dầu ≠ đầu (15.12.2026)
        ("E", "Công tác chuẩn bị mặt bằng thi công", ["Phần cấp điện"], "", None),
        ("E", "Cong tac don 1 chieu", ["Phan dien"], "", "SSSO"),            # gõ không dấu -> đoán theo ngữ cảnh
        ("E", "Cát lấp", ["Cong tac khac"], "", "DDE"),
        ("ELV", "Đầu dò khói quang điện", ["Hệ thống báo cháy"], "", "FA"),
        ("E", "Dầu DO cho máy phát chạy thử", ["Phần máy phát điện"], "", "GEN"),
        ("E", "Dau DO cho may phat chay thu", ["Phan may phat"], "", "GEN"),
        ("E", "Bồn dầu ngầm 2000L", ["Phần máy phát điện"], "", "GEN"),
        ("E", "Tủ điện phân phối: vỏ tủ tole, phụ kiện đấu nối", ["Hệ thống cấp nguồn"], "", "DB"),   # đấu ≠ dầu
        ("F", "Công tác dòng chảy", ["Hệ thống sprinkler"], "", "FVAL"),   # CĐT gõ sai dấu, vẫn là công tắc
        # cát lấp / đào lấp hệ thống chờ: mã ĐÀO ĐẤT của HỆ mà nó phục vụ (DDE/DDP/DDF) (người dùng chốt 15.12.2026, alias TLDA)
        ("E", "Cát lấp  hệ thống MEP chờ", ["Công tác khác", "Phần cấp điện + TTLL"], "", "DDE"),   # "MEP" chung -> hệ của mục
        ("P", "Cát lấp hệ thống MEP chờ", ["Công tác khác"], "", "DDP"),
        ("E", "Cát lấp hệ thống cấp nước chờ", ["Công tác khác"], "", "DDP"),      # hệ ghi rõ trong dòng thắng hệ của mục
        ("P", "Cát đệm mương cáp điện", ["Công tác khác"], "", "DDE"),
        ("E", "Lấp cát rãnh ống PCCC", ["Công tác khác"], "", "DDF"),
        ("E", "Mương cáp trung thế bao gồm (đào, lấp đất, băng cảnh báo, rải cát)", ["Hệ thống trung thế"], "", "MVCIV"),   # trọn gói
        ("P", "Bình Lọc Cát SF-01/02-B, Q = 30m3/h", ["Thiết bị xử lý nước"], "", "SWIMMING"),   # bình lọc cát ≠ cát lấp (không ra DDP)
        ("E", "Cat lap he thong thoat nuoc cho", ["Cong tac khac"], "", "DDP"),   # gõ không dấu
        ("E", "Đào lấp đất hệ thống cấp nước chờ", ["Công tác khác"], "", "DDP"),
        ("E", "Đào lấp đất hệ thống MEP chờ", ["Công tác khác"], "", "DDE"),
        ("E", "Cắt mặt đường bê tông", ["Công tác khác"], "", None if False else None),
        # hệ báo trộm -> BURGLAR (người dùng duyệt 15.12.2026); cáp/ống trong nhóm giữ mã cáp/ống
        ("ELV", "Đầu dò hồng ngoại", ["Thiết bị đầu cuối", "Hệ thống báo trộm bao gồm thiết bị chính, cáp điện, ống luồn"], "", "BURGLAR"),
        ("ELV", "Còi báo trộm", ["Thiết bị đầu cuối"], "", "BURGLAR"),
        ("ELV", "Công tắc cửa cuốn", ["Thiết bị đầu cuối", "Burglar alarm system"], "", "BURGLAR"),
        ("ELV", "Cáp tín hiệu 2x0.75mm2", ["Hệ thống báo trộm"], "", "CABE"),
        ("E", "CB cóc 20A cho máy nước nóng (bao gồm đế âm + mặt)", ["Ổ cắm, công tắc"], "", "SSSO"),   # kèm đế âm vẫn là SSSO
        # mã mới người dùng chốt 16.12.2026 (BOQ BNM)
        ("MVAC", "Insect screen", [], "", "ISN"),
        ("MVAC", "Lưới chắn côn trùng", [], "", "ISN"),
        ("MVAC", "Fresh air louver c/w IS Cửa lấy gió tươi kèm lưới chắn côn trùng", [], "", "LOUV"),   # kèm lưới vẫn là louver
        ("P", "Odor control cap Chụp lọc xử lý khử mùi", [], "", "OCC"),
        ("P", "Chụp lọc khử mùi DN100", [], "", "OCC"),
        ("P", "Flanged socket MJ Môí nối MJ", [], "", "FSMJ"),
        ("P", "Mối nối MJ DN110", [], "", "FSMJ"),
        # 16.12.2026 người dùng chốt: NRD, FMNZ, LOUV, MFD, FCO, VCOWL, WM
        ("MVAC", "Non-return damper (NRD) 1250x1250", [], "", "NRD"),
        ("MVAC", "Motorized fire damper 800x400", [], "", "MFD"),
        ("MVAC", "Exhaust air louver c/w I.S (EAL)", [], "", "LOUV"),
        ("MVAC", "250x200", ["Fresh air louver (FAL) c/w I.S"], "", "LOUV"),       # kích thước dưới louver (trước: AIRG)
        ("MVAC", "200x200", ["Insect screen"], "", "ISN"),                          # trước: AIRG/VCD
        ("MVAC", "1250x1250", ["Non-return damper (NRD)"], "", "NRD"),             # trước: FVAL
        ("F", "Nozzle 360° Đầu phun FM200, 360°", [], "", "FMNZ"),
        ("F", "FM200 cylinder type 175L", [], "", "FM200"),
        ("P", "Floor clean out DN100", [], "", "FCO"),
        ("P", "Vent cowl with screen DN100", [], "", "VCOWL"),
        ("P", "Water meter DN50", [], "", "WM"),
        ("MVAC", "FAG-1000x650 kèm lưới chắn côn trùng FAG-1000x650 with insect screen", ["Miệng gió Air Grilles / Louvers"], "", "AIRG"),
        ("MVAC", "PRD 1300x400", ["PRD", "Fire damper (FD)"], "", "VCD"),            # van gió xả áp, không phải chặn lửa
    ]
    from autocode import parent_rule, fallback_code
    pr = [("F", "Gate valve Van cổng", [], "FVAL"), ("F", "Check Valve Van 1 Chiều", [], "FVAL"), ("P", "Y-Strainer Y lọc", [], "PVAL"),
          ("F", "Fire hydrant pipe (HDPE) Ống nước chữa cháy", [], "HDPEP"), ("P", "Cold water supply pipe (PPR-PN10)", [], "PPRP"),
          ("P", "Stormwater pipe (uPVC, PN10)", [], "uPVCP"), ("P", "Wastewater & vent pipe (uPVC, PN8)", [], "uPVCP"),
          ("MVAC", "Thermal insulation 25mm thickness", ["Drain pipe (uPVC, class D)"], "CONINSU"),
          ("MVAC", "Thermal insulation 20mm thickness", ["Refrigerant pipe (copper)"], "COPINSU"),
          ("P", "Insulated for drainage pipe, thick 50mm", [], None),          # cách âm ống nước thải: giữ PINSU (không theo luật cha)
          ("MVAC", "Ductwork - PAU", [], None),                                # không phải tiêu đề đáng tin -> giữ DUCT theo ngữ cảnh
          ("F", "Fire water pipe", [], None),                                  # không ghi vật liệu -> giữ mã cũ
          # soát 6 BOQ thật 16.12.2026: van GIÓ trong hệ điều hòa không phải van nước chiller; vòi nước vệ sinh không theo luật van
          ("MVAC", "Van chăn lửa có động cơ (MFD) EI90", [], "MFD"), ("MVAC", "Van xả áp (PRD)", [], "VCD"),
          ("MVAC", "Van điều chỉnh lưu lượng (VCD)", [], "VCD"), ("MVAC", "Pressure independent control valve", [], "PICVVAL"),
          ("MVAC", "Check valve", [], "CHVAL"), ("MVAC", "Isolating valve", [], "CHVAL"),
          ("P", "Vòi nước + Van Khóa Water Tap + Isolation Valve", [], None),
          ("MVAC", "Make-up water pipe (PPR, PN10)", [], "PPRP"),            # người dùng chốt 16.12.2026 (trước: DUCTINSU)
          ("F", "Sign glass", [], "SGLS"), ("F", "Sight glass DN50", [], "SGLS"),   # mã mới SGLS (trước: FSTK/AEROSOL)
          ("F", "Fire water pipe (SS 316, SCH40)", [], None),                # ống inox PCCC: giữ FSTK (người dùng chốt)
          ("MVAC", "Insect screen (I.S)", [], "ISN"), ("MVAC", "Air duct (GI sheet Z180)", [], "DUCT"), ("P", "Flanged adapter MJ Môí nối MJ", [], "FSMJ")]
    badp = [(s, h, w, parent_rule(s, h, c)) for s, h, c, w in pr if parent_rule(s, h, c) != w]
    assert not badp, ("tiêu đề cha đáng tin sai", badp)
    fb = [("Temperature sensor", "MSENSOR"), ("Cable, conduits, junction boxes, fittings, hangers supports and access", "SUBM"), ("Ống PPR DN20", None)]
    badf = [(d, w, fallback_code(d)) for d, w in fb if fallback_code(d) != w]
    assert not badf, ("mã cho dòng chưa có mã sai", badf)
    assert any(x[1] == "CONDGI" for x in LIB_), "thư viện mã phải có CONDGI"
    assert not any(x[1] == "ESTK" for x in LIB_), "ESTK đã gộp vào CONDGI – không còn trong thư viện"
    cases += [("E", "LDB.B", ["HỆ THỐNG TỦ ĐIỆN HẠ THẾ", "HỆ THỐNG MÁY PHÁT ĐIỆN DỰ PHÒNG"], "HỆ THỐNG TỦ ĐIỆN HẠ THẾ", "DB"),
              ("E", "FCC.L1", ["HỆ THỐNG TỦ ĐIỆN HẠ THẾ", "PHẦN TRƯỜNG HỌC", "Hệ thống tiếp địa an toàn điện nhẹ"], "", "DB")]
    nfd = lambda x: unicodedata.normalize("NFD", x)
    cases += [(s, nfd(d), [nfd(c) for c in ctx], nfd(sec or ""), want) for s, d, ctx, sec, want in cases]
    bad = [(s, d, want, S(s, d, ctx, sec)) for s, d, ctx, sec, want in cases if S(s, d, ctx, sec) != want]
    assert not bad, bad
    # dòng quy cách con (chỉ kích thước) -> lấy mã dòng cha (người dùng duyệt 15.12.2026, BOQ BNM)
    from autocode import is_spec_only
    spec_yes = ["0.58mm thickness", "EAG-300 x 300", "EAG-EC-1200 x 1000", "600 x 600 c/w IS", "2000 x 800mm", "500x300", "DN110", "Ø110", "Dày 0.58mm"]
    spec_no = ["Temperature sensor", "Cable, conduits, junction boxes", "Ống PPR DN20", "Quạt hướng trục 1000 m3/h", "Tủ điện DB-1",
               "Cáp 4x16mm2 Cu/XLPE", "Van DN50", "1", "Ống gió 0.58mm"]
    wrong = [s for s in spec_yes if not is_spec_only(s)] + [s for s in spec_no if is_spec_only(s)]
    assert not wrong, ("nhận diện dòng quy cách con sai", wrong)
    from codelib import LIB
    assert any(x[0] == "C" and x[1] == "LEED" for x in LIB), "thư viện mã phải có LEED"
    for c in ("FANEI", "PICVVAL"):
        assert any(x[0] == "C" and x[1] == c for x in LIB), f"thư viện mã phải có {c}"
    return f"gán mã theo khung MIS VER 01 OK ({len(cases)} trường hợp)"


def check_frame_multi(path, report):
    wb = openpyxl.load_workbook(path)
    ws = wb["B5 MEP"]
    assert ws["M9"].value.strip() == "Remark" and ws["G9"].value == "Contractor's Quantity", "không được chèn cột khi form có sẵn KL nhà thầu"
    assert ws["O9"].value == "UNIT RATE SELECTED", ("vùng làm việc bắt đầu O (sau M + 1 cột đệm)", ws["O9"].value)
    r = 14                                                     # Cu/XLPE/PVC 4C-16mm2
    assert ws[f"G{r}"].value == f'=IF(F{r}="","",F{r})', "giữ nguyên KL nhà thầu của form"
    assert ws[f"K{r}"].value == f"=H{r}+I{r}+J{r}", ws[f"K{r}"].value
    assert ws[f"L{r}"].value == f"=N(G{r})*K{r}", ws[f"L{r}"].value
    assert ws[f"H{r}"].value == f"=ROUND(O{r}*$O$2,0)", ws[f"H{r}"].value
    H = {ws.cell(9, c).value: c for c in range(15, 45) if ws.cell(9, c).value}
    code_c = H["Code1_Sys"]
    assert ws.cell(16, code_c).value is None and ws[f"L16"].value is None, "dòng ĐVT 'Note' không phải hạng mục"
    # dòng Thành tiền "Excluded" (CĐT loại trừ, by Civil): KHÔNG dựng khung giá, giữ chữ Excluded (chốt 15.12.2026)
    rx = next(rr for rr in range(11, ws.max_row + 1) if str(ws[f"C{rr}"].value).startswith("Concrete plinth"))
    assert ws[f"L{rx}"].value == "Excluded" and ws[f"H{rx}"].value is None and ws.cell(rx, code_c).value is None, (ws[f"L{rx}"].value, ws[f"H{rx}"].value)
    assert not (ws.cell(rx, code_c).border.left and ws.cell(rx, code_c).border.left.style), "dòng Excluded không kẻ ô vùng làm việc"
    # dòng "Rate only, no total amount": VẪN dựng đơn giá, giữ chữ ở Thành tiền, KHÔNG có FOR SUMIF
    ro = next(rr for rr in range(11, ws.max_row + 1) if str(ws[f"C{rr}"].value).startswith("ATS module"))
    assert ws[f"H{ro}"].value == f"=ROUND(O{ro}*$O$2,0)" and ws[f"L{ro}"].value == "Rate only, no total amount", (ws[f"H{ro}"].value, ws[f"L{ro}"].value)
    assert ws.cell(ro, H["FOR SUMIF"]).value is None, "Rate only: không cộng tổng"
    # hệ theo mục: RATE ghi hệ từng dòng – cáp dưới "Cable for ACMV system" vẫn là E; FCU -> MVAC; PPR -> P; bình CC -> F
    rt = wb["RATE"]
    sysd = {rt.cell(i, 2).value: rt.cell(i, 23).value for i in range(6, rt.max_row + 1) if rt.cell(i, 2).value}   # W = HỆ
    assert sysd.get("Cu/XLPE/PVC 4C-16mm2") == "E", sysd
    assert sysd.get("Fan coil unit FCU-01") == "MVAC" and sysd.get("PPR pipe PN10 DN25") == "P", sysd
    assert sysd.get("Portable fire extinguisher 4kg") == "F", sysd
    assert sysd.get("IP dome camera 4MP") == "ELV", ("sheet B10.3.2-ELV phải là hệ ELV", sysd.get("IP dome camera 4MP"))
    # (15.12.2026) nhóm "Bọc cách nhiệt": ống = PINSU, khép ở dòng vật tư phụ; nhóm ống sau lại PPRP.
    # Tiêu đề "HỆ THỐNG ĐIỀU HÒA…" (STT công thức) đổi hệ -> quạt là MVAC; ĐVT "lưu ý" không dựng khung
    codes = {rt.cell(i, 2).value: rt.cell(i, 6).value for i in range(6, rt.max_row + 1) if rt.cell(i, 2).value}   # F = mã
    assert codes.get("PPR - PN20 - DN25 - 13mm") == "PINSU", codes.get("PPR - PN20 - DN25 - 13mm")
    assert codes.get("PPR - PN20 - DN32") == "PPRP", ("nhóm cách nhiệt phải khép ở dòng vật tư phụ", codes.get("PPR - PN20 - DN32"))
    assert sysd.get("Wall mounted fan EAF-02") == "MVAC", ("tiêu đề HỆ THỐNG… (STT công thức) phải đổi hệ", sysd.get("Wall mounted fan EAF-02"))
    rn = next(rr for rr in range(11, ws.max_row + 1) if str(ws[f"C{rr}"].value).startswith("The Contractor shall not"))
    assert ws[f"H{rn}"].value is None and ws.cell(rn, code_c).value is None, "dòng ĐVT 'lưu ý' không phải hạng mục"
    # mô tả chỉ có cỡ: RATE tách theo nhóm (ống uPVC DN100 ≠ van cổng DN100)
    assert "uPVC pipe – DN100" in sysd and "Gate valve – DN100" in sysd and "DN100" not in sysd, list(sysd)
    tot = max(rr for rr in range(11, ws.max_row + 1) if "SUBTOTAL(9,L11" in str(ws[f"L{rr}"].value))
    pa = ws.print_area if isinstance(ws.print_area, str) else ws.print_area[0]
    assert pa.split("!")[-1].replace("$", "") == f"A1:M{tot}", ("vùng in tới dòng tổng bill (không có chữ TOTAL)", pa, tot)
    sm = wb["Summary"]
    assert sm["F8"].value and "WEC" in sm["F8"].value and sm["F20"].value == f"='B5 MEP'!L{tot}", (sm["F8"].value, sm["F20"].value)
    # tiêu đề Amount CĐT gộp E8:E9 -> tiêu đề THÀNH TIỀN WEC gộp F8:F9, cùng nền (lỗi 15.12.2026: F9 trắng)
    assert "F8:F9" in {str(m) for m in sm.merged_cells.ranges}, "tiêu đề WEC ở Summary phải gộp như cột THÀNH TIỀN"
    # (15.12.2026) file xuất từ Google Sheets: hàm CONCAT phải có tiền tố _xlfn. (thiếu -> add-in ghi vào file đang mở báo
    # "internal error", tính ra #NAME?); chữ "CONCAT(" trong chuỗi giữ nguyên; định dạng có điều kiện #REF! bị bỏ, quy tắc tốt giữ
    fx = [c.value for row in sm.iter_rows() for c in row if isinstance(c.value, str) and "CONCAT" in c.value]
    assert len(fx) >= 2 and all(v.startswith("=_xlfn.CONCAT(") and '"-CONCAT(x)"' in v for v in fx), fx
    for w_ in wb.worksheets:
        for c in (c for row in w_.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")):
            assert not re.search(r"(?<![\w.])(CONCAT|TEXTJOIN|IFS|XLOOKUP)\(", re.sub(r'"[^"]*"', '""', c.value)), \
                (w_.title, c.coordinate, c.value)
            # file Google Sheets mở trong Excel rồi "Dùng file đang mở": Excel trả '_xludf.CONCAT(' (#NAME?) -> phải về _xlfn.
            assert "_xludf.CONCAT" not in c.value.upper().replace("_XLUDF", "_xludf"), (w_.title, c.coordinate, c.value)
    cfr = [str(f) for rng in sm.conditional_formatting for rule in rng.rules for f in (rule.formula or [])]
    assert not any("#REF!" in f for f in cfr) and any("$E14<0" in f for f in cfr), cfr
    assert any("_xlfn" in x for x in report["log"]["info"]), report["log"]["info"]
    assert sm["F8"].fill.fgColor.rgb.endswith("FF0000"), sm["F8"].fill.fgColor.rgb
    warns = (report.get("log") or {}).get("warn") or []
    assert not any("THÀNH TIỀN" in w for w in warns), warns
    # PART: chỉ mục B (thoát nước mưa) có khung; đường & cảnh quan giữ nguyên; Summary lấy ô TỔNG PHẦN MEP
    e6 = wb["B6 Land&Ext"]
    rows = {str(e6[f"C{rr}"].value): rr for rr in range(11, e6.max_row + 1)}
    assert e6[f"H{rows['uPVC D160']}"].value == f"=ROUND(O{rows['uPVC D160']}*$O$2,0)", "mục MEP phải có khung"
    # PART phân cấp (chốt 15.12.2026): mục xây dựng (hàng rào sát XLNT, công tác cọc) không dựng; điện hạ thế trong Trạm XLNT có khung
    for nm in ("Excavation for fence footing", "Precast pile D300", "Site cleaning"):
        assert e6[f"H{rows[nm]}"].value is None, (nm, "mục xây dựng trong sheet PART không được dựng khung", e6[f"H{rows[nm]}"].value)
    rw = rows["Cu/PVC 1Cx2.5mm2 wiring"]
    assert e6[f"H{rw}"].value == f"=ROUND(O{rw}*$O$2,0)", "mục 'Công tác điện hạ thế' trong Trạm XLNT phải có khung"
    assert sysd.get("Cu/PVC 1Cx2.5mm2 wiring") == "E", sysd.get("Cu/PVC 1Cx2.5mm2 wiring")
    # (15.12.2026) mục "Phần thiết bị" trơn (thiết bị sân chơi) không dựng khung; cảnh quan: lỗ thoát nước = FDRD, tưới = IRRIGATION
    assert e6[f"H{rows['Spring rider PGE-1']}"].value is None, "mục 'Phần thiết bị' trơn không phải MEP"
    for nm, want in (("Weep hole WH", "FDRD"), ("Irrigation system", "IRRIGATION")):
        rr_ = rows[nm]
        assert e6[f"H{rr_}"].value == f"=ROUND(O{rr_}*$O$2,0)", (nm, "phải có khung")
        assert codes.get(nm) == want, (nm, "mã", want, codes.get(nm))
    for nm in ("Asphalt paving 50mm", "Grass planting"):
        assert e6[f"H{rows[nm]}"].value is None and e6[f"L{rows[nm]}"].value.startswith("=IF(ISNUMBER"), (nm, "phần không MEP giữ nguyên")
    t6 = rows["TOTAL CARRIED TO SUMMARY"]
    # Người dùng chốt 15.12.2026: KHÔNG tạo ô "TỔNG PHẦN MEP" (kể cả form không chèn cột) – Summary/INDEX trỏ dòng TỔNG CỘNG
    extra = [c.coordinate for row in e6.iter_rows() for c in row if isinstance(c.value, str) and "TỔNG PHẦN MEP" in c.value]
    assert not extra, ("không được tạo ô TỔNG PHẦN MEP", extra)
    assert sm["F22"].value == f"='B6 Land&Ext'!L{t6}", sm["F22"].value
    cc6 = next(cc for cc in range(14, 45) if str(e6.cell(9, cc).value).startswith("Code1"))
    for nm, want in (("Water Closet (WC-01)", "SANT"), ("Stainless steel safety rail", "SANT"), ("Vanity counter 1200x600", "SANT"), ("Floor drain (FD-02)", "FDRD")):
        rt = wb["RATE"]                      # chế độ RATE: mã nằm ở dòng RATE có cùng mô tả (cột F)
        codes = {str(rt[f"F{rr}"].value) for rr in range(1, rt.max_row + 1) if any(str(x.value).endswith(nm) for x in rt[rr])}
        assert want in codes, (nm, want, codes)
    return "khung form nhiều hệ OK (không chèn cột, L=N(G)*K, K gồm Vận chuyển, hệ theo mục, dòng tổng bill, Summary 'Amount')"


def check_ncc(path_k, quote_out="/work/baogia.xlsx"):
    """Điền giá NCC từ báo giá (dien_ncc.py, chốt 16.12.2026): khớp theo kích thước + từ khóa + mã, không AI.
    Báo giá GIẢ LẬP (không phải số liệu thật)."""
    import dien_ncc
    import chon_gia
    q = openpyxl.Workbook()
    s = q.active
    s.title = "Bao gia"
    s["B1"] = "BẢNG BÁO GIÁ (giả lập)"
    for c, v in zip("ABCDEFG", ["STT", "Tên hàng hóa", "Quy cách", "ĐVT", "Hãng SX", "Đơn giá", "Thành tiền"]):
        s[f"{c}3"] = v
    rows = [(1, "Ống PPR PN10", None, None, None, None),
            ("", "DN25", None, "m", "HÃNG A", 25000),
            (2, "Van cổng", "DN100", "cái", "HÃNG B", 1500000),
            (3, "Van cổng gang DN80", None, "cái", "HÃNG B", 1200000),
            (4, "Cáp CXV 2x2.5mm2", None, "m", "HÃNG C", 9000),
            (5, "Đèn LED downlight 12W", None, "bộ", "HÃNG D", 85000),
            (6, "Ống uPVC D110", None, "m", "HÃNG E", 60000),
            (7, "Ống PPR PN10 D32", None, "m", "HÃNG A", 33000)]
    for i, r in enumerate(rows, start=4):
        for c, v in zip("ABCDEF", r):
            s[f"{c}{i}"] = v
        s[f"G{i}"] = 1 if r[5] else None
    q.save(quote_out)
    items, info = dien_ncc.read_quote(quote_out)
    assert len(items) == 7, (len(items), info)
    assert items[0]["text"].startswith("Ống PPR PN10") and items[1]["text"].endswith("DN100"), [x["text"] for x in items[:2]]
    # kích thước khác nhau không bao giờ khớp
    assert dien_ncc.size_check(dien_ncc.sizes("Cu/XLPE 3C-25mm2"), dien_ncc.sizes("Cáp CXV 2x2.5mm2")) == "no"
    assert dien_ncc.size_check(dien_ncc.sizes("Van DN100"), dien_ncc.sizes("Van DN80")) == "no"
    assert dien_ncc.size_check(dien_ncc.sizes("Ống PPR DN25"), dien_ncc.sizes("Ống PPR D32")) == "conv"
    assert dien_ncc.size_check(dien_ncc.sizes("Miệng gió 600x300"), dien_ncc.sizes("Grille 300x600")) == "ok"
    # "chắc chắn" chỉ khi hai bên ghi như nhau (soát trên BOQ thật 16.12.2026): báo giá thêm chữ / BOQ ghi rõ hơn / khác số -> "cần xem" hoặc loại
    lv = lambda b, q: dien_ncc.score(b, None, {"text": q}, [b])[1]
    assert lv("Van cổng DN100", "Van cổng DN100") == "sure"
    assert lv("Van cổng DN100", "Van cổng gang DN100") == "review", "báo giá có từ không có ở BOQ"
    assert lv("1Cx10mm2 Cu/XLPE/PVC", "1Cx10mm2 Cu/PVC") != "sure", "BOQ ghi rõ hơn (XLPE)"
    assert lv("Cửa kiểm soát loại C", "Cửa kiểm soát loại A") != "sure", "loại A ≠ loại C"
    assert lv("Bộ chuyển mạch 24 cổng UTP", "Bộ chuyển mạch 16 cổng UTP") is None, "khác số cổng"
    assert lv("Tủ MCCP-SP.1-BF", "Tủ MCCP-SP-BF") != "sure", "khác mã hiệu"
    assert lv("Tường gạch dày 200mm", "Ống gió 0.48mm") is None, "chữ đơn vị mm không phải từ khóa chung"
    # (17.12.2026, người dùng duyệt) cụm Việt/Anh theo hệ: khớp được EN<->VN; khác LOẠI cùng nhóm thì loại hẳn
    pairs_ok = [("Van cổng DN100", "Gate valve DN100"), ("Van một chiều DN80", "Check valve DN80"),
                ("Van giảm áp DN50", "Pressure reducing valve DN50"), ("Đầu phun sprinkler hướng lên 68 độ", "Upright sprinkler 68"),
                ("Đầu phun hướng xuống 68 độ", "Pendent sprinkler head 68"), ("Bơm bù áp", "Jockey pump"),
                ("Bình bột 4kg", "Powder extinguisher 4kg"), ("Bình CO2 5kg", "CO2 fire extinguisher 5kg"),
                ("Quạt hút khí thải", "Exhaust fan"), ("Quạt cấp gió tươi", "Fresh air fan"),
                ("Đèn chiếu sáng sự cố", "Emergency light"), ("Đèn exit", "Exit sign"), ("Tủ điện phân phối", "Distribution board"),
                ("Cút thép DN50", "Steel elbow DN50"), ("Khớp nối mềm DN100", "Flexible joint DN100"),
                ("Phễu thu sàn D100", "Floor drain D100"), ("Bảo ôn ống đồng 13mm", "Copper pipe insulation 13mm"),
                ("Đầu báo khói", "Smoke detector"), ("Đồng hồ áp suất", "Pressure gauge"),
                ("Van hút đáy DN100", "Foot Valve DN100"), ("Van phao DN50", "Float valve DN50"), ("Van chặn DN40", "Sluice valve DN40"),
                ("Van cân bằng DN50", "Static Balancing Valve DN50")]
    for b, q in pairs_ok:
        assert lv(b, q) in ("sure", "review"), ("phải khớp EN/VN", b, q, dien_ncc.score(b, None, {"text": q}, [b]))
    traps = [("Van cổng DN100", "Check valve DN100"), ("Van cổng DN100", "Butterfly valve DN100"), ("Van một chiều DN80", "Gate valve DN80"),
             ("Van giảm áp DN50", "Safety valve DN50"), ("Van báo động DN150", "Check valve DN150"),
             ("Đầu phun hướng lên 68 độ", "Pendent sprinkler head 68"), ("Đầu phun hướng xuống 68 độ", "Sidewall sprinkler 68"),
             ("Máy bơm chữa cháy điện", "Diesel fire pump"), ("Máy bơm chữa cháy diesel", "Jockey pump"),
             ("Bình bột 4kg", "CO2 fire extinguisher 4kg"), ("Quạt hút khí thải", "Fresh air fan"), ("Quạt hút khói", "Stair pressurization fan"),
             ("Đèn chiếu sáng sự cố", "Exit sign light"), ("Đèn âm trần", "Emergency light"),
             ("Tủ điện phân phối DB-1", "Main switchboard"), ("Co 90 độ thép DN50", "Steel tee DN50"), ("Tê thép DN50", "Steel reducer DN50"),
             # (18.12.2026, báo giá van thật) van phao ≠ van hút đáy, van giảm áp ≠ van hút đáy, relief ≠ air valve, hút đáy ≠ van bi
             ("Float valve Van phao DN100", "Foot Valve DN100"), ("Van giảm áp DN150", "Foot Valve DN150"),
             ("Pump casing relief valve DN25", "Air valve DN25"), ("Van hút đáy DN50", "Ball valve DN50"), ("Van phao DN150", "Ball valve DN150")]
    for b, q in traps:
        s_, l_, w_ = dien_ncc.score(b, None, {"text": q}, [b])
        assert l_ is None and w_.startswith("khác loại"), ("khác loại phải bị loại", b, q, s_, l_, w_)
    assert dien_ncc.type_clash(dien_ncc.words("Đèn sự cố + đèn exit"), dien_ncc.words("Exit sign")) is None, "BOQ gộp 2 loại vẫn khớp từng loại"
    two_v = [{"text": "Check valve DN100", "desc": "Check valve DN100", "price": 900000, "qty": 7},
             {"text": "Gate valve DN100", "desc": "Gate valve DN100", "price": 1200000, "qty": 7}]
    m = dien_ncc.best_match("Van cổng DN100", None, two_v, ["Van cổng DN100"], qty=7)
    assert m and m["i"] == 1, ("van cổng phải lấy giá gate valve, không phải check valve", m)

    wf = openpyxl.load_workbook(path_k)
    res = {}
    for name in ("BILL 4.5", "BILL 4.3"):
        g = chon_gia.OpenpyxlGrid(wf[name], None)
        res[name] = (dien_ncc.plan_sheet(g, items, "NCC GIẢ", "16.12"), chon_gia.detect(g), wf[name])
    p, cols, ws = res["BILL 4.5"]
    R = chon_gia.col_letter(cols["SUPP"][0])
    D = cols["desc"]
    byrow = {str(ws.cell(w["row"], D).value): w for w in p["writes"]}
    ppr = [w for w in p["writes"] if "PPR" in str(ws.cell(w["row"], D).value)]
    assert len(ppr) == 2 and all(w["value"] == 25000 and w["sure"] and w["addr"].startswith(R) for w in ppr), ppr
    assert byrow["Van cổng DN100"]["value"] == 1500000 and byrow["Van cổng DN100"]["sure"], byrow.get("Van cổng DN100")
    assert not any("vật tư phụ" in str(ws.cell(w["row"], D).value).lower() for w in p["writes"]), "Phần F: bỏ dòng vật tư phụ"
    up = [w for w in p["writes"] if "uPVC" in str(ws.cell(w["row"], D).value)]
    assert up and up[0]["value"] == 60000, up
    # (16.12.2026, theo skill điền giá gốc (chat Claude)) nhãn HÃNG-dd.mm ở hàng KHÔNG phải dòng hạng mục, ngay trên dòng giá;
    # giá ghi dạng công thức =số (không ROUND)
    assert p["labels"] and all(re.fullmatch(r"[^-]+-16\.12", l["text"]) for l in p["labels"]), p["labels"]
    assert any(l["text"] == "NCC GIẢ/HÃNG A-16.12" for l in p["labels"]), p["labels"]   # 17.12.2026: NCC khác hãng -> NCC/HÃNG-dd.mm
    assert all(l["addr"].startswith(R) for l in p["labels"]), p["labels"]
    # (17.12.2026, người dùng yêu cầu) HÃNG THEO TỪNG HẠNG MỤC BÁO GIÁ: một báo giá nhiều hãng -> nhãn theo hãng dòng được khớp
    assert dien_ncc.item_brand({"brand": "HÃNG B / Korea"}) == "HÃNG B" and dien_ncc.item_brand({"brand": "Việt Nam"}) == ""
    assert dien_ncc.item_brand({"brand": "", "text": "Van bướm DN100, Hãng: OMEGA, xuất xứ Ý"}) == "OMEGA"
    assert dien_ncc.item_brand({"brand": "", "text": "Van bướm DN100"}) == ""
    import copy as _cp
    itb = _cp.deepcopy(items)
    for x in itb:
        x.pop("_brand", None)
        x["brand"] = "HÃNG B" if "Van cổng" in x["text"] else ("" if "uPVC" in x["text"] else x["brand"])
    pb = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(openpyxl.load_workbook(path_k)["BILL 4.5"], None), itb, "NCC GIẢ", "16.12")
    vb = [w for w in pb["writes"] if "Van cổng" in w["quote"]]
    assert vb and all("Hãng: HÃNG B" in w["note"] for w in vb), vb
    lbb = {l["text"] for l in pb["labels"]}
    assert all(t.endswith("-16.12") and "HÃNG B" not in t for t in lbb) or any(l["brand"] == "HÃNG B" for l in pb["labels"]), lbb
    for l in pb["labels"]:                       # nhãn của cụm = hãng nhiều dòng nhất trong cụm
        ws_ = [w for w in pb["writes"] if w["addr"] in l["for"]]
        if ws_ and all("Van cổng" in w["quote"] for w in ws_):
            assert l["text"] == "NCC GIẢ/HÃNG B-16.12", l
    # NCC có hãng riêng (hãng A báo kèm hãng B) -> hãng B chỉ ghi HÃNG-dd.mm ; NCC chỉ là đại lý -> NCC/HÃNG-dd.mm
    for x in itb:
        x.pop("_brand", None)
    po_ = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(openpyxl.load_workbook(path_k)["BILL 4.5"], None), itb, "HÃNG A", "16.12")
    assert po_["labels"] and not any("/" in l["text"] for l in po_["labels"]), po_["labels"]
    up_ = [w for w in pb["writes"] if "uPVC" in w["quote"]]
    assert up_ and up_[0]["_lb"] == "HÃNG A", ("dòng không ghi hãng -> hãng nhiều dòng nhất của báo giá", up_[0]["_lb"])
    M3 = dien_ncc.quote_meta([], [{"brand": "HÃNG A"}, {"brand": "HÃNG A"}, {"brand": "HÃNG B / Korea"}], "x.xlsx")
    assert M3["brand"] == "HÃNG A" and M3["brands"] == ["HÃNG A", "HÃNG B"], M3
    U = cols["unit"]
    for l in p["labels"]:
        lr = int(l["addr"][len(R):])
        assert ws.cell(lr, U).value in (None, ""), ("nhãn không được ghi vào dòng hạng mục", l)
        for a in l["for"]:
            rr = int(a[len(R):])
            assert lr < rr and all(ws.cell(x, U).value not in (None, "") for x in range(lr + 1, rr)), ("nhãn phải ngay trên cụm dòng giá", l)
    assert all(w["formula"] == "=%d" % w["value"] for w in p["writes"]), [w["formula"] for w in p["writes"]]
    p3, cols3, ws3 = res["BILL 4.3"]
    b3 = {str(ws3.cell(w["row"], cols3["desc"]).value): w for w in p3["writes"]}
    assert b3["Cáp CXV 2x2.5mm2"]["value"] == 9000, b3
    assert "Cu/XLPE/PVC/FR 3C-25mm2" not in b3, "3C-25mm2 không được khớp cáp 2x2.5"
    assert b3["Đèn LED downlight 12W"]["value"] == 85000, b3
    assert "Bệ máy phát điện" not in b3 and "Tủ điện tổng MSB 2500A" not in b3, b3
    unused = {it["desc"] for it in items if not it.get("_used")}
    assert "Van cổng gang DN80" in unused, unused
    # cột SUPP1 đã có dữ liệu ở nhóm -> sang SUPP2 (không ghi đè)
    for w in ppr:
        ws[w["addr"]] = 11111
    p2 = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(ws, None), items, "NCC 2", "17.12")
    ppr2 = [w for w in p2["writes"] if "PPR" in str(ws.cell(w["row"], D).value)]
    assert ppr2 and all(w["addr"].startswith(chon_gia.col_letter(cols["SUPP"][1])) for w in ppr2), ppr2
    # (16.12.2026) "Chuyển cho Claude": chỉ phần add-in không tự làm, kèm câu lệnh cho Claude for Excel
    van = byrow["Van cổng DN100"]
    H = dien_ncc.handoff({"sheets": [p, p3], "unused": [{"ref": "Bao gia!7", "desc": "Van cổng gang DN80", "price": 1200000}]},
                         skipped=["BILL 4.5!" + van["addr"]], ncc="NCC GIẢ", date="16.12", quote_name="baogia.xlsx")
    assert "sheet" not in H, "18.12.2026: không tạo sheet trong BOQ CĐT"
    todo = {(r[1], r[2]): r for r in H["rows"]}
    assert ("BILL 4.5", van["addr"]) in todo and todo[("BILL 4.5", van["addr"])][6] == 1500000, "ô không tick phải chuyển cho Claude"
    assert not any(r[2] == ppr[0]["addr"] and r[1] == "BILL 4.5" for r in H["rows"]), "ô đã tick (chắc chắn) không chuyển"
    vtp_rows = {w_r for w_r in range(1, ws.max_row + 1) if "vật tư phụ" in str(ws.cell(w_r, D).value).lower()}
    assert not any(r[1] == "BILL 4.5" and int(r[2][len(R):]) in vtp_rows for r in H["rows"] if r[2]), "không chuyển dòng vật tư phụ"
    assert any(r[3] == "Tìm giá trong báo giá" for r in H["rows"]), "dòng cùng nhóm chưa khớp phải chuyển"
    assert any("Van cổng gang DN80" in r[5] for r in H["rows"]), "hạng mục báo giá chưa dùng phải chuyển"
    assert H["prompt"].startswith("/dien-gia ") and "baogia.xlsx" in H["prompt"] and "TPM_CHO_CLAUDE" not in H["prompt"], H["prompt"]
    assert "KHÔNG tạo sheet mới" in H["prompt"] and "Ô BILL 4.5!" + van["addr"] in H["prompt"] and "Van cổng gang DN80" in H["prompt"], "việc phải nằm trong câu lệnh"
    assert H["quote_count"] == 0 and "đính kèm" in H["prompt"], "không có danh sách báo giá -> vẫn nhắc đính kèm file"
    # (17–18.12.2026) toàn bộ hạng mục báo giá nằm TRONG câu lệnh (không ghi sheet) -> không cần kéo file báo giá
    qi = [{"ref": "Bao gia!5", "desc": "Van cổng DN100", "unit": "cái", "qty": 7, "price": 1500000, "amount": 10500000, "brand": "ARV", "note": "đã điền"},
          {"ref": "Bao gia!7", "desc": "Van cổng gang DN80", "unit": "cái", "qty": 2, "price": 1200000, "amount": 2400000, "brand": "", "note": ""}]
    H2 = dien_ncc.handoff({"sheets": [p, p3], "unused": [], "quote_items": qi}, skipped=[], ncc="NCC GIẢ", date="16.12", quote_name="baogia.xlsx")
    assert H2["quote_count"] == 2 and "Bao gia!7 | Van cổng gang DN80 | cái | 2 | 1,200,000" in H2["prompt"], H2["prompt"][-400:]
    assert "KHÔNG cần file báo giá" in H2["prompt"], H2["prompt"]

    # ---- (16.12.2026) bổ sung theo skill điền giá gốc (chat Claude)
    # nhãn
    assert dien_ncc.make_label("Wilo", "15/12/2026") == "WILO-15.12"
    assert dien_ncc.make_label("Wilo", "15.12", "Wilo VN", multi=True, discount=2, suffix="(VE)") == "WILO VN/WILO-15.12(2%)(VE)"
    assert dien_ncc.price_formula(126500000) == "=126500000" and dien_ncc.price_formula(25000, 1.05) == "=25000*1.05"
    # đọc số PDF: vá chữ số bị tách, số thập phân, bỏ "VAT 10%"
    pg = dien_ncc.parse_group
    assert pg("4 71,720,000") == 471720000 and pg("1,00") == 1.0 and pg("1.500,5") == 1500.5 and pg("1,500.5") == 1500.5
    sp = dien_ncc.split_line("5 Tủ MSB 2000A tủ 1 4 71,720,000 4 71,720,000")
    assert sp and sp["qty"] == 1 and sp["price"] == 471720000 and sp["unit"] == "tủ" and sp["text"] == "Tủ MSB 2000A", sp
    sp = dien_ncc.split_line("4 Cáp CXV 4x25mm2 m 1.500,5 185.000 277.592.500")
    assert sp and sp["qty"] == 1500.5 and sp["price"] == 185000, sp
    sp = dien_ncc.split_line("6 Ống thép DN50 SCH40 m 36 210.000 7.560.000 VAT 10%")
    assert sp and sp["price"] == 210000 and sp["amount"] == 7560000, sp
    assert dien_ncc.split_line("7 Đèn LED bộ 1 85.000 85.000")["price"] == 85000, "dòng chỉ có 3 số vẫn đọc được"
    # bơm: lưu lượng / cột áp (l/s quy đổi m3/h) + mã thiết bị
    assert dien_ncc.qh("Bơm Q=30m3/h, H=40m") == dien_ncc.qh("Pump 8.33 l/s @ 40m") == {(30.0, 40.0)}, dien_ncc.qh("Pump 8.33 l/s @ 40m")
    assert dien_ncc.codes("Bơm cấp nước WP-01 (AHU-1/2)") == {"WP-01", "AHU-1/2"}
    assert lv("Bơm nước sinh hoạt WP-01, Q=30m3/h, H=40m", "Pump WP-01 8.33 l/s @ 40m head") == "sure", "trùng mã + Q/H"
    assert lv("Bơm nước sinh hoạt WP-01, Q=30m3/h, H=40m", "Pump WP-01 30 m3/h @ 50m") is None, "khác cột áp"
    # số lượng phân xử khi hai dòng báo giá ngang điểm khác giá
    two = [{"text": "Van cổng DN100", "price": 1500000, "brand": "", "qty": 4}, {"text": "Van cổng DN100", "price": 1600000, "brand": "", "qty": 7}]
    m = dien_ncc.best_match("Van cổng DN100", None, two, ["Van cổng DN100"], qty=7)
    assert m["level"] == "sure" and m["i"] == 1, m
    assert dien_ncc.best_match("Van cổng DN100", None, two, ["Van cổng DN100"], qty=5)["level"] == "review"
    # PDF giả lập -> đối chiếu tổng -> phụ phí PRELIM
    wv = openpyxl.load_workbook(path_k, data_only=True)
    snap = snapshot_of(openpyxl.load_workbook(path_k), wv, "BILL 4.5")

    def pdf(total):
        return [["CÔNG TY GIẢ LẬP – BẢNG BÁO GIÁ", "STT Tên hàng ĐVT SL Đơn giá Thành tiền", "Ống PPR PN10",
                 "1 DN25 m 100 25.000 2.500.000", "2 Van cổng DN100 cái 2 1 500.000 3.000.000",
                 "3 Phí vận chuyển lô 1 500.000 500.000", f"Tổng cộng: {total}", "Thuế VAT 10% 600.000"], []]
    P = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {"fee": "prelim"}, pdf("6.000.000"))
    assert P["quote_items"] and len(P["quote_items"]) == P["items"] and all("desc" in q and "price" in q for q in P["quote_items"]), "kết quả khớp phải kèm toàn bộ hạng mục báo giá (Chuyển cho Claude)"
    assert P["items"] == 3 and P["check"]["ok"] is True, P["check"]
    assert any("không có chữ" in x for x in P["quote_info"]), "trang PDF scan phải báo"
    assert P["fee_total"] == 500000 and P["factor"] == 1.09, (P["fee_total"], P["factor"], P["goods"])
    W = P["sheets"][0]["writes"]
    assert W and all(w["formula"].endswith("*1.09") for w in W), [w["formula"] for w in W]
    assert any(w["formula"] == "=25000*1.09" and w["sure"] for w in W), W
    assert not any("vận chuyển" in u["desc"] for u in P["unused"]), "phụ phí không phải hạng mục chưa khớp"
    P0 = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, pdf("6.000.000"))
    assert P0["factor"] is None and all(w["formula"] == "=%d" % w["value"] for w in P0["sheets"][0]["writes"]), "chưa trả lời phụ phí -> giá gốc"
    P2 = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, pdf("7.000.000"))
    assert P2["check"]["ok"] is False and not any(w["sure"] for w in P2["sheets"][0]["writes"]), "lệch tổng -> mọi ô cần xem"
    # báo giá cập nhật: ghi đè đúng cột đã có nhãn của NCC
    ws2 = openpyxl.load_workbook(path_k)["BILL 4.5"]
    lab = p["labels"][0]
    ws2[lab["addr"]] = "HÃNG A-01.12"
    for a in lab["for"]:
        ws2[a] = 20000
    pu = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(ws2, None), items, "NCC GIẢ", "16.12", {"brand": "HÃNG A", "update": True})
    wu = [w for w in pu["writes"] if w["addr"] in lab["for"]]
    assert wu and all(w["overwrite"] and w["old"] == 20000 for w in wu), wu
    assert any(l["addr"] == lab["addr"] and l["overwrite"] for l in pu["labels"]), pu["labels"]
    # (18.12.2026) báo giá cập nhật: trùng giá -> giữ nguyên ô (không tô đỏ); đổi giá -> chữ đỏ; ô cũ là số gõ tay -> cần xem
    wb3 = openpyxl.load_workbook(path_k)
    W0, L0 = P0["sheets"][0]["writes"], P0["sheets"][0]["labels"]
    l0 = next(l for l in L0 if len(l["for"]) >= 1)
    wb3["BILL 4.5"][l0["addr"]] = "NCC GIẢ-01.12"
    same_w = next(w for w in W0 if w["addr"] in l0["for"])
    wb3["BILL 4.5"][same_w["addr"]] = same_w["value"]
    others = [w for w in W0 if w["addr"] in l0["for"] and w is not same_w]
    for w in others:
        wb3["BILL 4.5"][w["addr"]] = "=%d" % (w["value"] + 1000)
    Pu = dien_ncc.plan([snapshot_of(wb3, wb3, "BILL 4.5")], None, "NCC GIẢ", "18.12", {"update": True}, pdf("6.000.000"))
    Wu = Pu["sheets"][0]["writes"]
    assert not any(w["addr"] == same_w["addr"] for w in Wu), "trùng giá -> không ghi lại"
    assert any(same_w["addr"] in x and "giữ nguyên" in x for x in Pu["sheets"][0]["info"]), Pu["sheets"][0]["info"]
    assert Wu and all(w["red"] for w in Wu), "báo giá cập nhật: ô ghi = chữ đỏ"
    P0b = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, pdf("6.000.000"))
    assert not any(w["red"] for w in P0b["sheets"][0]["writes"]), "lần điền thường: chữ đen"
    wb3["BILL 4.5"][same_w["addr"]] = same_w["value"] + 7
    Pu2 = dien_ncc.plan([snapshot_of(wb3, wb3, "BILL 4.5")], None, "NCC GIẢ", "18.12", {"update": True}, pdf("6.000.000"))
    wt = [w for w in Pu2["sheets"][0]["writes"] if w["addr"] == same_w["addr"]]
    assert wt and wt[0]["red"] and not wt[0]["sure"] and "gõ tay" in wt[0]["why"], wt
    pn = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(ws2, None), items, "NCC GIẢ", "16.12", {"brand": "HÃNG A"})
    assert not any(w["addr"] in lab["for"] for w in pn["writes"]), "không chọn cập nhật -> không ghi đè cột cũ"
    # (17.12.2026) nhãn cũ viết tên NCC khác cách (tên liền / tên miền email) vẫn nhận ra cột cũ; nhãn đại lý = NCC/HÃNG-dd.mm
    ws2[lab["addr"]] = "ALPHABETA-01.12"
    pa = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(ws2, None), items, "ABT", "16.12",
                             {"brand": "HÃNG A", "update": True, "aliases": ["ALPHA BETA TRADING", "ALPHABETA"]})
    wa = [w for w in pa["writes"] if w["addr"] in lab["for"]]
    assert wa and all(w["overwrite"] for w in wa), (wa, pa["info"])
    la = [l for l in pa["labels"] if l["addr"] == lab["addr"]]
    assert la and la[0]["overwrite"] and la[0]["text"] == "ABT/HÃNG A-16.12", la
    assert dien_ncc.label_owner("ALPHABETA-01.12", "ABT", "HÃNG A", ["ALPHA BETA TRADING"]) == "ncc", "chữ cái đầu ALPHA BETA TRADING = ABT"
    assert dien_ncc.label_owner("ABT/ HÃNG A-01.12", "ABT", "HÃNG A") == "ncc"
    assert dien_ncc.label_owner("OMEGA/HÃNG A-01.12", "ABT", "HÃNG A") is None, "nhãn của NCC khác cùng hãng: không đè"
    assert dien_ncc.label_owner("HÃNG A-01.12", "ABT", "HÃNG A") == "brand"
    ws2[lab["addr"]] = "OMEGA/HÃNG A-01.12"
    po = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(ws2, None), items, "ABT", "16.12", {"brand": "HÃNG A", "update": True})
    assert not any(w["addr"] in lab["for"] for w in po["writes"]), "cột của NCC khác cùng hãng không bị ghi đè"
    assert dien_ncc.make_label("HÃNG A", "08.12", "ABT", multi=True) == "ABT/HÃNG A-08.12"
    assert dien_ncc.make_label("HÃNG A", "08.12", "ABT") == "HÃNG A-08.12", "không phải đại lý / không trùng hãng: chỉ ghi hãng"
    assert dien_ncc.make_label("HÃNG A", "08.12", "") == "HÃNG A-08.12"
    M2 = dien_ncc.quote_meta(["Kính gửi: GAMMA JSC", "CÔNG TY TNHH THƯƠNG MẠI ALPHA BETA", "Email: sales@alphabeta.vn"], [], "bg.xlsx")
    assert "ALPHABETA" in M2["aliases"] and "ALPHA BETA" in M2["aliases"], M2
    # (16.12.2026, file DIEN GIA.txt) cảnh báo báo giá + phụ phí kiểm định + tổng người dùng nhập
    W_ = dien_ncc.quote_warnings(["Báo giá có hiệu lực 30 ngày", "Đơn giá chưa gồm VAT 8%", "Thuế VAT 10%", "MOQ: 100 m", "Giá ước lượng"])
    assert len(W_) == 4 and any("VAT ghi mâu thuẫn" in x for x in W_), W_
    assert dien_ncc._FEE.search(" phi kiem dinh binh chua chay ") and dien_ncc._FEE.search(" commissioning ")
    Pt = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {"total": 6000000},
                       [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Ống PPR PN10 DN25 m 100 25.000 2.500.000",
                         "2 Van cổng DN100 cái 2 1 500.000 3.000.000", "3 Ống uPVC D110 m 5 100.000 500.000"]])
    assert Pt["check"]["ok"] is True, Pt["check"]
    assert any("SL báo giá" in (w["why"] or "") for x in Pt["sheets"] for w in x["writes"]), "SL báo giá khác KL BOQ phải ghi chú"
    # ---- (16.12.2026, người dùng duyệt) 3 quy tắc khớp mới
    wq = openpyxl.load_workbook(path_k)                      # KL WEC là công thức chưa tính -> ghi số cho phép thử
    cq = chon_gia.detect(chon_gia.OpenpyxlGrid(wq["BILL 4.5"], None))
    bq = {}
    for k, w in enumerate(ppr):
        wq["BILL 4.5"].cell(w["row"], cq["qtyw"]).value = 40 + 30 * k
        bq[w["addr"]] = 40 + 30 * k
    for r_ in range(1, wq["BILL 4.5"].max_row + 1):
        cc_ = wq["BILL 4.5"].cell(r_, cq["qtyw"])
        if isinstance(cc_.value, str) and cc_.value.startswith("="):
            cc_.value = 2
    snap = snapshot_of(wq, wq, "BILL 4.5")
    tot_q = sum(bq.values())

    def pq(qty, extra=()):
        amt = int(qty * 25000)
        lines = ["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "Ống PPR PN10", f"1 DN25 m {qty:g} 25.000 {amt:,}".replace(",", ".")] + list(extra)
        tot = amt + sum(int(x.split()[-1].replace(".", "")) for x in extra)
        return [lines + [f"Tổng cộng: {tot:,}".replace(",", ".")]]
    # (3) một dòng báo giá – một dòng BOQ: SL báo giá ≠ tổng KL -> chỉ 1 ô chắc chắn, ô kia "cần xem"
    P1 = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, pq(tot_q + 7))
    w1 = [w for w in P1["sheets"][0]["writes"] if w["addr"] in bq]
    assert len(w1) == 2 and sum(w["sure"] for w in w1) == 1 and any("đã dùng cho" in w["why"] for w in w1), [(w["addr"], w["sure"], w["why"]) for w in w1]
    #     tổng KL các dòng BOQ = SL báo giá -> giữ cả hai, ghi chú
    P2 = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, pq(tot_q))
    w2 = [w for w in P2["sheets"][0]["writes"] if w["addr"] in bq]
    assert all(w["sure"] and "chung 1 dòng báo giá" in w["why"] for w in w2), [(w["sure"], w["why"]) for w in w2]
    #     báo giá không ghi SL (bảng đơn giá) -> không phân xử, giữ như cũ
    assert sum(w["sure"] for w in ppr) == 2
    # (2) ĐVT khác nhóm -> cần xem
    assert dien_ncc.unit_class("md") == dien_ncc.unit_class("m") == "dai" and dien_ncc.unit_class("bộ") == dien_ncc.unit_class("set") == "cai"
    assert dien_ncc.unit_class("cây") == "cay" and dien_ncc.unit_class("???") is None
    Pu = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {}, [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Van cổng DN100 cây 2 1.500.000 3.000.000", "Tổng cộng: 3.000.000"]])
    wu_ = [w for x in Pu["sheets"] for w in x["writes"] if "Van cổng" in w["boq"]]
    assert wu_ and not wu_[0]["sure"] and "ĐVT khác" in wu_[0]["why"], wu_
    # (16.12.2026, người dùng yêu cầu) báo giá theo cây/ống ghi chiều dài -> tự quy đổi về giá/m của BOQ
    pi = lambda txt, u: dien_ncc.pack_info({"text": txt, "unit": u})
    assert pi("Ống đồng D9.52 (1 cây = 8m)", "cây")["pack"]["val"] == 8
    assert pi("Ống đồng 15.88 dạng cây dài 5,8m", "cây")["pack"]["val"] == 5.8
    assert pi("Ống uPVC D110 L=4m", "ống")["pack"]["val"] == 4
    assert pi("Ống đồng cuộn 15m 6.35", "cuộn")["pack"]["val"] == 15
    assert pi("Tấm cách nhiệt 1220x2440mm dày 25", "tấm")["pack"] == {"kind": "area", "val": 2.9768, "txt": "1220x2440mm"}
    assert "pack" not in pi("Ống uPVC D110", "m") and "pack" not in pi("Van cổng DN100", "cái"), "ĐVT m/cái: không quy đổi"
    assert "8" not in dien_ncc.numbers(pi("Ống đồng D9.52 (1 cây = 8m)", "cây")["text"]), "bỏ số chiều dài khỏi phép khớp"
    Pc = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {},
                       [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Ống uPVC D110 (1 cây = 4m) cây 10 240.000 2.400.000", "Tổng cộng: 2.400.000"]])
    wc = [w for w in Pc["sheets"][0]["writes"] if "uPVC" in w["boq"]]
    assert wc and wc[0]["formula"] == "=240000/4" and wc[0]["value"] == 60000 and "quy đổi" in wc[0]["why"] and "ĐVT khác" not in wc[0]["why"], wc
    assert dien_ncc.price_formula(580000, 1.05, 8) == "=580000/8*1.05"
    # (16.12.2026) soát BOQ thật – 5 lỗi khớp người dùng duyệt sửa
    D = dien_ncc
    sc_ = lambda b, q, **k: D.score(b, None, dict({"text": q, "price": 1}, **k), [b])
    assert sc_("Cu/PVC 1C-16mm2", "PVC 1C x 16 mm2")[1] == "sure", sc_("Cu/PVC 1C-16mm2", "PVC 1C x 16 mm2")
    assert sc_("Cu/XLPE/PVC 1C-50mm2", "XP 1C x 50 mm2")[1] == "review", "XP = XLPE (BOQ ghi thêm vỏ PVC -> cần xem)"
    assert sc_("Cu/XLPE/PVC 1C-50mm2", "PVC 1C x 50 mm2")[1] is None, "XLPE ≠ PVC"
    assert sc_("Cu/PVC 1C-16mm2", "PVC 4C x 16 mm2")[1] is None, "khác số lõi"
    assert sc_("Cu/XLPE/PVC/DSTA/PVC 3 x 1C-95mm2 (24kV)", "XP 1C x 95 mm2")[1] is None, "trung thế"
    assert "195150" not in D.numbers(D.canon("Ống cam xoắn HDPE 195/150 XYZ195150"))
    assert D.sizes(D.canon("Ống HDPE 195/150"))["d"] == D.sizes(D.canon("HDPE conduit D195/150"))["d"]
    assert not D._FEE.search(" " + D.norm("Ống luồn tròn uPVC - Medium duty phi 20mm") + " ") and D._FEE.search(" phi van chuyen ")
    assert D.pack_info({"text": "Ống điện Medium PVC D20 MD20 cây/2.92m", "unit": None})["pack"]["val"] == 2.92
    assert sc_("DB-2.1", "DB-2.1 (Form 2B, IP54 Outdoor)")[1] == "sure", sc_("DB-2.1", "DB-2.1 (Form 2B, IP54 Outdoor)")
    assert sc_("Main switchboard MSB-01", "MSB-01 (Hãng A, Form 3B, IP42)")[1] == "sure"
    assert sc_("DB-2.1", "DB-2.2 (Form 2B, IP54 Outdoor)")[1] is None, "khác mã tủ"
    assert sc_("Tủ DB IP65", "Tủ DB IP54")[1] != "sure", "BOQ có ghi IP -> vẫn so"
    m_ = D.best_match("HDPE conduit D65/50", None, [{"text": "Ống cam xoắn HDPE 65/50 XYZ6550 Việt Nam", "price": 15000, "qty": 470},
                                                   {"text": "Ống cam xoắn HDPE 105/80 XYZ10580 Việt Nam", "price": 29000, "qty": 1000}], None, 470)
    assert m_ and m_["i"] == 0 and m_["level"] == "review", m_
    assert D.best_match("HDPE conduit D65/50", None, [{"text": "Ống cam xoắn HDPE 65/50", "price": 1, "qty": 10}], None, 470) is None, "SL khác -> không"
    # (16.12.2026) NỘI SUY GIÁ CÁP – chỉ khi người dùng yêu cầu, ghi vào CỘT NGƯỜI DÙNG GÕ, chữ đỏ
    cs = dien_ncc.cable_spec
    assert cs("Cáp CXV 2x2.5mm2") == {"key": "cu/xlpe", "cores": 2, "mm2": 2.5}
    assert cs("Cáp điện Cu/XLPE/PVC 4C-16mm2")["cores"] == 4 and cs("Cu/XLPE/PVC/FR 3C x 25mm2 cáp")["key"] == "cu/xlpe/fr"
    assert cs("Cáp Cu/XLPE/PVC 4x25+1x16mm2") is None and cs("Ống PPR DN25") is None
    assert dien_ncc.interp_column("v", [18, 19]) == 22 and dien_ncc.interp_column("SUPP 2", [18, 19]) == 19
    assert dien_ncc.interp_column("", [18]) is None and dien_ncc.interp_column("SUPP9", [18]) is None
    ci = lambda t, its: dien_ncc.cable_interp(t, [dict(x, ref=f"Q{i}", desc=x["text"], brand="CADIVI") for i, x in enumerate(its)])
    # 18.12.2026 chủ repo đổi quy tắc (ĐIỀN GIÁ CÁP): KHÔNG nội suy theo số lõi / chia-nhân giá cáp nhiều lõi nữa
    assert ci("Cáp CXV 3C-25mm2", [{"text": "Cáp CXV 2C-25mm2", "price": 200000, "unit": "m"},
                                  {"text": "Cáp CXV 4C-25mm2", "price": 380000, "unit": "m"}]) is None, "không nội suy theo lõi"
    assert ci("Cáp CXV 3C-25mm2", [{"text": "Cáp CXV 4C-25mm2", "price": 380000, "unit": "m"}]) is None, "không ÷4×3"
    # ---- QUY TẮC ĐIỀN GIÁ CÁP (18.12.2026)
    cpz = dien_ncc.cable_parse
    assert cpz("Cable 4x1C-70mm2 Cu/Mica/XLPE/LSHF") == {"mat": "LSHF", "n": 1, "s": 70.0, "m": 4, "ro1c": True}
    assert cpz("Cable 4x2x1C-185mm2 Cu/XLPE/PVC")["m"] == 8 and cpz("Cable 3x1Cx2.5mm2 Cu/PVC")["m"] == 3
    assert cpz("Cable 1x2C-2.5mm2 Cu/PVC/PVC")["n"] == 2 and cpz("Cable 1x6C-2.5mm2 Cu/PVC/PVC (ĐK)")["mat"] == "PVC/PVC/DK"
    assert cpz("Cable 3C-50mm2 Cu/Mica/XLPE/LSHF (E)")["n"] == 3 and cpz("Cáp Cu/Mica/XLPE/Fr-PVC 1C x 35mm²")["mat"] == "FR"
    assert cpz("Cu/XLPE/PVC 1x35mm2 0,6/1kV")["s"] == 35 and cpz("Cable 4Cx6mm2 XLPE/DSTA/PVC")["mat"] == "XLPE/DSTA"
    assert cpz("Đầu cos cáp Cu/XLPE 1C-35mm2") is None and cpz("Cáp CXV 4x25+1x16") is None
    qz = [dict(text=t, desc=t, price=p, unit="m", ref=f"Q{i}", brand="X") for i, (t, p) in enumerate([
        ("Cu/Mica/XLPE/LSHF 1x35mm2", 139495), ("Cu/Mica/XLPE/LSHF 1x4mm2", 24290), ("Cu/XLPE/PVC 4x70mm2", 900000),
        ("Cu/XLPE/PVC 1x70mm2", 200000), ("Cu/PVC/PVC 2x2.5", 15000), ("Cu/PVC/PVC 2x2.5 (ĐK)", 18000)])]
    cz = lambda b, *a: dien_ncc.cable_price(b, qz, *a)
    r_ = cz("Cable 3C-35mm2 Cu/Mica/XLPE/LSHF")
    assert r_["kind"] == "1c" and r_["i"] == 0 and r_["k"] == 3, r_                 # (b) 3 x giá 1 lõi
    r_ = cz("Cable 4x1C-70mm2 Cu/XLPE/PVC")
    assert r_["kind"] == "1c" and r_["i"] == 3 and r_["k"] == 4 and r_["alt"][0] == 900000, r_   # ghi rõ 1C: KHÔNG lấy cáp 4 lõi
    r_ = cz("Cable 4C-70mm2 Cu/XLPE/PVC")
    assert r_["kind"] == "exact" and r_["i"] == 2 and r_["k"] == 1 and r_["alt"][0] == 800000, r_   # (a) đúng 4 lõi
    r_ = cz("Cable 1x2C-2.5mm2 Cu/PVC/PVC")
    assert r_["kind"] == "exact" and r_["i"] == 4, r_                                 # không lấy dòng (ĐK)
    assert cz("Cable 1x2C-2.5mm2 Cu/PVC/PVC (ĐK)")["i"] == 5
    assert cz("Cable 3C-35mm2 Cu/XLPE/PVC")["kind"] == "none", "khác vật liệu (LSHF có 1x35) -> để trống"
    assert cz("Cable 3C-35mm2 Cu/Mica/XLPE/Fr-PVC")["kind"] == "none", "Mica/Fr-PVC ≠ Mica/LSHF"
    assert cz("Cable 3C-50mm2 Cu/Mica/XLPE/LSHF")["kind"] == "none", "không tự nội suy/ngoại suy"
    assert cz("Cable 3C-50mm2 Cu/Mica/XLPE/LSHF", True)["kind"] == "none", "nội suy không ngoại suy"
    r_ = cz("Cable 3C-50mm2 Cu/Mica/XLPE/LSHF", False, True)
    assert r_["kind"] == "extrap" and r_["formula"] == "=3*(24290+(139495-24290)*(50-4)/(35-4))", r_
    r_ = cz("Cable 3C-10mm2 Cu/Mica/XLPE/LSHF", True)
    assert r_["kind"] == "interp" and r_["formula"] == "=3*(24290+(139495-24290)*(10-4)/(35-4))", r_
    assert cz("Ống PPR DN25") is None and dien_ncc.price_formula(139495, None, None, None, 1.05, None, 3) == "=139495*3*1.05"
    f_, v_, w_, _ = ci("Cáp CXV 3C-35mm2", [{"text": "Cáp CXV 3C-25mm2", "price": 300000, "unit": "m"},
                                           {"text": "Cáp CXV 3C-50mm2", "price": 550000, "unit": "m"}])
    assert f_ == "=300000+(550000-300000)*(35-25)/(50-25)" and v_ == 400000 and "tiết diện" in w_
    assert ci("Cáp CXV 3C-70mm2", [{"text": "Cáp CXV 3C-25mm2", "price": 1, "unit": "m"}, {"text": "Cáp CXV 3C-50mm2", "price": 2, "unit": "m"}]) is None, "không ngoại suy"
    assert ci("Cáp CXV 3C-35mm2", [{"text": "Cáp CVV 3C-25mm2", "price": 1, "unit": "m"}, {"text": "Cáp CXV/FR 3C-50mm2", "price": 2, "unit": "m"}]) is None, "khác loại cáp"
    qc = [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Cáp CXV 2x1.5mm2 m 100 10.000 1.000.000",
           "2 Cáp CXV 2x4mm2 m 100 20.000 2.000.000", "Tổng cộng: 3.000.000"]]
    sne = snapshot_of(wq, wq, "BILL 4.3")              # sheet điện có "Cáp CXV 2x2.5mm2"
    P0 = dien_ncc.plan([sne], None, "NCC GIẢ", "16.12", {}, qc)
    assert not [w for w in P0["sheets"][0]["writes"] if w.get("interp")], "không yêu cầu -> không nội suy"
    Pn = dien_ncc.plan([sne], None, "NCC GIẢ", "16.12", {"interp_cable": True}, qc)
    assert not [w for w in Pn["sheets"][0]["writes"] if w.get("interp")] and any("chưa nhập cột" in x for x in Pn["sheets"][0]["info"]), Pn["sheets"][0]["info"]
    Pv = dien_ncc.plan([sne], None, "NCC GIẢ", "16.12", {"interp_cable": True, "interp_col": "W"}, qc)
    wn = [w for w in Pv["sheets"][0]["writes"] if w.get("interp")]
    assert len(wn) == 1 and wn[0]["addr"].startswith("W") and wn[0]["formula"] == "=10000+(20000-10000)*(2.5-1.5)/(4-1.5)", wn
    assert any(lb["text"].endswith("(NS)") and wn[0]["addr"] in lb["for"] for lb in Pv["sheets"][0]["labels"]), Pv["sheets"][0]["labels"]
    # ưu tiên cột của NCC (người dùng gõ "NCC"): ô nội suy vào đúng cột SUPP của NCC, chung nhãn NCC
    Pk = dien_ncc.plan([sne], None, "NCC GIẢ", "16.12", {"interp_cable": True, "interp_col": "NCC"}, qc)
    wk = [w for w in Pk["sheets"][0]["writes"] if w.get("interp")]
    assert len(wk) == 1 and wk[0]["addr"][0] in "RSTUVWX" and wk[0]["formula"] == wn[0]["formula"], wk
    assert any(wk[0]["addr"] in lb["for"] and not lb["text"].endswith("(NS)") for lb in Pk["sheets"][0]["labels"]), Pk["sheets"][0]["labels"]
    # (18.12.2026) ĐIỀN GIÁ CÁP trên plan: không có cáp 2 lõi -> 2 x giá 1 lõi cùng vật liệu; khác vật liệu -> để trống, báo trong bảng cáp
    q1 = [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Cáp CXV 1x2.5mm2 m 100 5.000 500.000", "Tổng cộng: 500.000"]]
    P1 = dien_ncc.plan([sne], None, "NCC GIẢ", "18.12", {}, q1)
    w1 = [w for w in P1["sheets"][0]["writes"] if "2x2.5" in w["boq"]]
    assert w1 and w1[0]["formula"] == "=5000*2" and w1[0]["value"] == 10000 and w1[0]["sure"], w1
    c1 = [c for c in P1["sheets"][0]["cables"] if "2x2.5" in c["boq"]]
    assert c1 and c1[0]["kind"] == "1c" and c1[0]["k"] == 2 and c1[0]["price"] == 5000, c1
    q2 = [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Cáp CVV 2x2.5mm2 m 1200 9.000 10.800.000", "Tổng cộng: 10.800.000"]]
    P2c = dien_ncc.plan([sne], None, "NCC GIẢ", "18.12", {}, q2)
    assert not [w for w in P2c["sheets"][0]["writes"] if "2x2.5" in w["boq"]], "CVV (PVC/PVC) ≠ CXV (XLPE): không lấy dù SL trùng"
    assert any(c["kind"] == "none" for c in P2c["sheets"][0]["cables"]), P2c["sheets"][0]["cables"]
    # (1) PRELIM theo phạm vi: phí kiểm định van chỉ nhân cho van; vận chuyển nhân cho mọi hạng mục
    Ps = dien_ncc.plan([snap], None, "NCC GIẢ", "16.12", {"fee": "prelim"},
                       pq(tot_q, ["2 Van cổng DN100 cái 2 1.500.000 3.000.000", "3 Phí kiểm định van cổng lô 1 300.000 300.000",
                                  "4 Phí vận chuyển lô 1 500.000 500.000"]))
    fr = {f["desc"][:12]: f for f in Ps["fees"]}
    assert len(Ps["fees"]) == 2 and any(f["scope"] for f in Ps["fees"]) and any(not f["scope"] for f in Ps["fees"]), Ps["fees"]
    goods_all = int(tot_q * 25000) + 3000000
    kv, kp = round(1 + 300000 / 3000000 + 500000 / goods_all, 2), round(1 + 500000 / goods_all, 2)
    ws_ = {w["boq"][:9]: w["formula"] for w in Ps["sheets"][0]["writes"]}
    assert ws_.get("Van cổng ") == f"=1500000*{kv:g}", (ws_, kv)
    assert any(f == f"=25000*{kp:g}" for k, f in ws_.items() if "PPR" in k or k.startswith("DN")) or f"=25000*{kp:g}" in ws_.values(), (ws_, kp)
    assert Ps["factor"] is None, "nhiều hệ số theo phạm vi -> không có hệ số chung"

    # (16.12.2026) soát BOQ thật toàn bộ – quy tắc khớp bổ sung (dữ liệu giả)
    assert "1c-2.5mm2" in D.canon("Dây đồng Cu/PVC 2.5mm2"), "cáp/dây không ghi số lõi = 1 lõi"
    assert sc_("Cu/PVC 1C-16mm2", "Cáp đồng bọc Cu/PVC 16mm2 -0,6/1kV")[1] is not None, "0,6/1kV không coi là số khác"
    assert sc_("Cu/PVC 1C-16mm2", "Cáp đồng bọc Cu/PVC 16mm2 -06/1kV")[1] is not None, "OCR đọc 0,6/1kV thành 06/1kV"
    assert sc_("Cu/XLPE/PVC/DSTA/PVC 3C-240mm2 (24kV)", "Cáp ngầm trung thế Cu/XLPE/PVC/DSTA/PVC 3x240mm2 -12,7/22(24)kV")[1] is not None, "12,7/22(24)kV = cấp 24kV"
    assert sc_("Elbow 1000A", "Change of Direction 90 độ (Elbow) 1000A")[1] is not None, "thuật ngữ BOQ trong ngoặc của báo giá"
    # (17.12.2026) tên hạng mục là chính: BOQ "Feeder 1250A" = báo giá "Thanh dẫn (Feeder)- DÒNG SP - 1250A 3P4W…" -> chắc chắn
    assert sc_("Feeder 1250A", "Thanh dẫn (Feeder)- XY-WAY - 1250A 3P4W+GE AL-AL IP54 INDOOR")[1] == "sure", sc_("Feeder 1250A", "Thanh dẫn (Feeder)- XY-WAY - 1250A 3P4W+GE AL-AL IP54 INDOOR")
    assert sc_("MCCB 4P 100A", "MCCB 3P 100A")[1] != "sure", "BOQ ghi số cực khác báo giá -> không chắc chắn"
    # (17.12.2026) công thức ghi số đầy đủ: không ra dạng 2.58e+06; tỷ giá/hệ số lớn không bị rút gọn
    assert D.price_formula(1234567, None, 2.5, 1234567.5, None) == "=1234567*1234567.5/2.5", D.price_formula(1234567, None, 2.5, 1234567.5, None)
    assert "+".join(f"{D._fnum(q)}*{D._fnum(p)}" for q, p in [(5, 3000000.0), (4, 5000000.0)]) == "5*3000000+4*5000000"
    assert "e+" not in D.price_formula(9876543.21, 1.05, None, None, None)
    assert "flange end" in D.canon("Đầu nối với tủ điện (Flangend)")
    assert not D._FEE.search(" " + D.norm("Phí gia công lắp ráp tủ") + " "), "phí gia công là giá hạng mục, không phải phụ phí"
    assert D.price_formula(45, None, None, 26200, 1.69) == "=45*26200*1.69" and D.price_formula(45, 1.05, None, 26200) == "=45*26200*1.05"
    # PDF scan đọc bằng OCR (trang có dòng đầu @@OCR): STT đầu dòng bỏ, thành tiền bị che một phần vẫn đối chiếu được
    oi, oinfo, _ = D.read_pdf_lines([["@@OCR", "STT Tên hàng ĐVT SL Đơn giá Thành tiền",
                                       "1 Cáp đồng bọc Cu/PVC 16mm2 m 470 15.000 7.050.000",
                                       "2 Cáp đồng bọc Cu/PVC 25mm2 m 120 29.000 ..480.000",
                                       "3 Ống nhựa PVC D20 m 300 8.500"]])
    og = {(it["qty"], it["price"]): it for it in oi}
    assert set(og) == {(470, 15000), (120, 29000), (300, 8500)}, og
    assert og[(470, 15000)]["desc"].startswith("Cáp") and og[(470, 15000)]["unit"] == "m", og[(470, 15000)]
    assert not og[(120, 29000)]["ocr_unchecked"] and og[(300, 8500)]["ocr_unchecked"], "dòng không có thành tiền -> chưa đối chiếu"
    assert all("OCR" in it["ref"] for it in oi) and any("OCR" in x for x in oinfo)
    Po = dien_ncc.plan([sne], None, "NCC GIẢ", "16.12", {}, [["@@OCR", "STT Tên hàng ĐVT SL Đơn giá Thành tiền",
                                                              "1 Cáp CXV 2x2.5mm2 m 7 10.000"]])
    wo = [w for w in Po["sheets"][0]["writes"] if "2.5" in w["boq"]]
    assert wo and not wo[0]["sure"] and "OCR" in wo[0]["why"], wo
    # PDF mô tả nhiều dòng: hạng mục chỉ ghi "Model…", Q/H nằm ở dòng SAU dòng giá; bảng bơm có cột Q(m3/h) H(m)
    pi_, _, _ = D.read_pdf_lines([["STT MÔ TẢ SL ĐƠN GIÁ THÀNH TIỀN", "Bơm lọc trục ngang hiệu A",
                                    "1 Model: XY10-3 * C/O: X 2 15.000.000 30.000.000", "Q = 12 m/h, H = 30 m", "Motor: 4 kW"]])
    assert len(pi_) == 1 and D.qh(pi_[0]["text"]) == {(12.0, 30.0)} and "Bơm lọc" in pi_[0]["text"], pi_
    pc_, _, _ = D.read_pdf_lines([["STT HỆ THỐNG MODEL Q(m3/h) H(m) S.lg Đơn giá Thành tiền",
                                    "5 Bơm chìm 9 25 ABC.40.40 2 15.000.000 30.000.000"]])
    assert D.qh(pc_[0]["text"]) == {(9.0, 25.0)}, pc_
    assert sc_("Booster pump BP-01: Q=15 m3/h, H=60m", "Bơm trục đứng Model ZZ32-6 Q=15 m3/h H=60m")[1] == "review", "Q/H trùng, model hãng khác mã BOQ"
    # phụ kiện đi kèm (khớp nối nhanh ngay dưới bơm) cộng vào giá bơm, luôn cần xem
    ia_ = [{"desc": "Bơm chìm 9 25 ABC.40", "qty": 2, "price": 15000000}, {"desc": "Khớp nối nhanh Auto coupling DN40", "qty": 2, "price": 2500000}]
    D.mark_accessories(ia_)
    assert ia_[0]["acc"] == [1] and ia_[1]["acc_of"] == 0
    assert D.price_formula(15000000, 1.02, add=[2500000]) == "=(15000000+2500000)*1.02" and D.price_formula(15000000, add=[2500000]) == "=15000000+2500000"
    assert D.price_value(15000000, None, add=[2500000]) == 17500000
    # (17.12.2026) cộng gộp phụ kiện: vỏ MBA SL = tổng SL các MBA phía trên; vỏ ghi công suất -> MBA cùng công suất
    ib_ = [{"desc": "Máy biến áp khô 1000kVA", "qty": 2, "price": 500000000}, {"desc": "Máy biến áp khô 1250kVA", "qty": 1, "price": 600000000},
           {"desc": "Vỏ MBA IP21", "qty": 3, "price": 40000000}]
    D.mark_accessories(ib_)
    assert ib_[0]["acc"] == [2] and ib_[1]["acc"] == [2], ib_
    ic_ = [{"desc": "MBA khô 1000kVA", "qty": 1, "price": 1}, {"desc": "MBA khô 1250kVA", "qty": 2, "price": 2},
           {"desc": "Vỏ tủ cho MBA 1000KVA IP21", "qty": 1, "price": 3}, {"desc": "Vỏ tủ cho MBA 1250KVA IP21", "qty": 2, "price": 4}]
    D.mark_accessories(ic_)
    assert ic_[0]["acc"] == [2] and ic_[1]["acc"] == [3], ic_
    # thiết bị EN/VN: đúng một dòng cùng loại + cùng công suất -> cần xem; Dyn11 / 22kV / số hiệu tiêu chuẩn không phải mã hiệu
    mt_ = D.best_match("Dry transformer TR-01, 1250kVA, 22kV/0.4kV", None, [dict(x, text=x["desc"]) for x in ib_])
    assert mt_ and mt_["i"] == 1 and mt_["level"] == "review", mt_
    assert D.tags(D.canon("Máy biến áp khô 22/0,4kV, Dyn-11, IP00, theo TC8525")) == set()
    # BOQ không ghi cỡ, báo giá nhiều cỡ cùng loại -> đề xuất cỡ nhỏ nhất (cần xem)
    pv_ = [{"text": "Ống điện PVC D25", "desc": "Ống điện PVC D25", "price": 2}, {"text": "Ống điện PVC D20", "desc": "Ống điện PVC D20", "price": 1}]
    mp_ = D.best_match("PVC conduit", None, pv_)
    assert mp_ and mp_["i"] == 1 and mp_["level"] == "review" and "cỡ nhỏ nhất" in mp_["why"], mp_
    # thuật ngữ trong ngoặc khớp từ của chính dòng BOQ (tiêu đề nhóm ghép vào không làm lệch)
    me_ = D.best_match("Busway 1000A Elbow 1000A", None, [{"text": "Thanh dẫn (Feeder) 1000A", "price": 1, "qty": 13},
                                                         {"text": "Phí gia công co ngang (H. Elbow Workmanship) - 1000A", "price": 2, "qty": 3},
                                                         {"text": "Phí gia công co dọc (V. Elbow Workmanship) - 1000A", "price": 4, "qty": 3}], None, None, "Busway 1000A")
    # (17.12.2026) BOQ một dòng co, báo giá tách ngang/dọc: luôn giá CAO HƠN (không bình quân, kể cả KL bằng nhau)
    assert me_ and "avg" not in me_ and me_["i"] == 2 and me_["level"] == "review" and "giá cao hơn" in me_["why"], me_
    q3_ = [{"text": "Thanh dẫn (Feeder) 1000A", "price": 1, "qty": 13},
           {"text": "Phí gia công co ngang (H. Elbow Workmanship) - 1000A", "price": 2, "qty": 3},
           {"text": "Phí gia công co dọc (V. Elbow Workmanship) - 1000A", "price": 4, "qty": 3}]
    me_ = D.best_match("Busway 1000A Elbow 1000A", None, q3_, None, 6, "Busway 1000A")
    assert me_ and "avg" not in me_ and me_["i"] == 2 and me_["level"] == "review", me_
    me_ = D.best_match("Busway 1000A Elbow 1000A", None, q3_, None, 5, "Busway 1000A")
    assert me_ and "avg" not in me_ and me_["i"] == 2, me_
    me_ = D.best_match("Busway 1000A Co ngang 1000A", None, q3_, None, 3, "Busway 1000A")
    assert me_ and "avg" not in me_ and me_["i"] == 1, me_           # BOQ tách riêng co ngang -> đúng giá co ngang
    # (17.12.2026) PHỤ KIỆN cộng thẳng vào thiết bị và tính chung thành tiền thiết bị khi tính PRELIM; PRELIM chỉ lấy từ PHÍ
    Pk_ = dien_ncc.plan([snap], None, "NCC GIẢ", "17.12", {"fee": "prelim"},
                        [["STT Tên hàng ĐVT SL Đơn giá Thành tiền", "1 Van cổng DN100 cái 2 1.500.000 3.000.000",
                          "2 Khớp nối nhanh DN100 cái 2 500.000 1.000.000", "3 Phí vận chuyển lô 1 400.000 400.000", "Tổng cộng 4.400.000"]])
    wk_ = [w for w in Pk_["sheets"][0]["writes"] if "Van cổng" in w["boq"]]
    assert wk_ and wk_[0]["formula"] == "=(1500000+500000)*1.1" and not wk_[0]["sure"], wk_
    assert any("Đối chiếu PRELIM" in x and "4,400,000" in x for x in Pk_["quote_info"]), Pk_["quote_info"]
    assert D._FEE.search(" chi phi bao tri he thong ") and D._FEE.search(" phi chay thu ")
    # (17.12.2026) chọn báo giá là tự đọc Tên NCC (bên báo giá, không phải bên nhận), Ngày, Hãng
    M_ = dien_ncc.quote_meta(["CÔNG TY TNHH THƯƠNG MẠI KỸ THUẬT ALPHA BETA", "Địa chỉ: 1 Đường A", "Kính gửi: CÔNG TY CP XÂY DỰNG GAMMA",
                              "Ngày: 05/11/2026   Hiệu lực đến 30/11/2026"], [{"brand": "HÃNG X"}, {"brand": "HÃNG X"}, {"brand": "Y"}], "BG GAMMA.xlsx")
    assert (M_["ncc"], M_["date"], M_["brand"]) == ("ALPHA BETA", "05.11", "HÃNG X"), M_
    M_ = dien_ncc.quote_meta(["Kính gửi | CÔNG TY GAMMA", "CÔNG TY CỔ PHẦN DELTA (DELTA CABLES)"], [], "x.xlsx")
    assert M_["ncc"] == "DELTA" and M_["date"] == "", M_
    M_ = dien_ncc.quote_meta(["Kính gửi: GAMMA JSC", "OMEGA CO., LTD", "SIGMA PUMPS CO., LTD"], [], "Quotation Sigma - GAMMA - 20261203.pdf")
    assert M_["ncc"] == "OMEGA" and M_["date"] == "03.12", M_     # ưu tiên công ty không có trong tên file; ngày lấy từ tên file
    # (17.12.2026) THÀNH PHẦN cùng thiết bị: phụ kiện lắp đặt + phí hiệu chuẩn ngay dưới, cùng SL -> cộng vào thiết bị;
    # phí vận chuyển (chung) vẫn PRELIM; hàng đứng riêng (mặt bích) không gộp; phí hiệu chuẩn ĐVT lô không gộp
    it_ = [{"desc": "Đồng hồ nước DN50", "qty": 2, "price": 3000000}, {"desc": "Bộ phụ kiện lắp đặt đồng hồ DN50", "qty": 2, "price": 400000},
           {"desc": "Phí hiệu chuẩn đồng hồ", "qty": 2, "price": 250000, "fee": True}, {"desc": "Mặt bích DN50", "qty": 2, "price": 90000},
           {"desc": "Phí vận chuyển", "qty": 1, "price": 500000, "fee": True}, {"desc": "Van cổng DN80", "qty": 1, "price": 900000},
           {"desc": "Phí kiểm định", "qty": 1, "price": 300000, "fee": True, "unit": "lô"}]
    D.mark_accessories(it_)
    assert it_[0].get("acc") == [1, 2] and it_[2]["fee"] is False, it_[:3]
    assert it_[3].get("acc_of") is None and it_[4]["fee"] and it_[6]["fee"] and it_[6].get("acc_of") is None, it_[3:]
    # (17.12.2026) theo file nguyên tắc skill gốc: giá gồm VAT -> cảnh báo; nhiều phương án -> cảnh báo; cột giá sau giảm
    assert any("ĐÃ GỒM VAT" in x for x in D.quote_warnings(["Đơn giá trên đã bao gồm VAT 10%"]))
    assert not any("ĐÃ GỒM VAT" in x for x in D.quote_warnings(["Đơn giá chưa bao gồm VAT"]))
    assert any("NHIỀU PHƯƠNG ÁN" in x for x in D.quote_warnings(["OPTION 2: Hệ thống báo cháy địa chỉ"]))
    assert D._find_header([["STT", "Mô tả", "ĐVT", "SL", "Đơn giá", "Đơn giá sau giảm", "Thành tiền"]])[1]["price"] == 5
    # (18.12.2026, báo giá van thật – trước đó KHÔNG ghi được ô nào): câu dài trong thư ngỏ có cả "mô tả" và "giá" không phải tiêu đề
    hq = [["Mô tả chi tiết về hàng hóa, giá cả, xuất sứ và bảo hành xin vui lòng xem các trang tiếp theo.", "", "", ""],
          ["BÁO GIÁ THIẾT BỊ", "", "", ""], ["STT", "TÊN THIẾT BỊ", "Số lượng", "Đơn giá (VND)"]]
    i_, c_ = D._find_header(hq)
    assert i_ == 2 and c_["desc"] == 1 and c_["price"] == 3 and c_["qty"] == 2, (i_, c_)
    # van/khớp nối trên ống nhựa ghi DN63/DN90/DN110/DN160 (= đường kính ngoài) -> quy đổi DN50/80/100/150, mức cần xem
    for b_, q_ in (("Gate valve DN110", "Gate valve DN100"), ("Van cổng DN90", "Gate valve DN80"), ("Van cổng DN160", "Gate valve DN150"),
                   ("Khớp nối mềm DN63", "Expansion Joint DN50")):
        assert D.score(b_, None, {"text": q_}, [b_])[1] == "review", (b_, q_, D.score(b_, None, {"text": q_}, [b_]))
    assert D.score("Van cổng DN40", None, {"text": "Gate valve DN32"}, ["Van cổng DN40"])[1] is None, "DN40 là DN chuẩn – không quy đổi"
    assert D.score("Flexible connector DN100", None, {"text": "Expansion Joint DN100"}, ["Flexible connector DN100"])[1] in ("sure", "review")
    # phụ kiện không có dòng BOQ riêng: ắc quy -> tủ (theo tỉ lệ), đế -> các loại đầu báo, món chung cụm bình chia đều cho số bình
    na_ = [{"desc": "Tủ điều khiển xả khí 2 vùng", "qty": 1, "price": 10000000}, {"desc": "Ắc quy 12V 7Ah", "qty": 2, "price": 500000},
           {"desc": "Đầu báo khói quang", "qty": 10, "price": 400000}, {"desc": "Đầu báo nhiệt", "qty": 5, "price": 300000},
           {"desc": "Đế đầu báo", "qty": 15, "price": 50000}, {"desc": "Bình FM200 80kg", "qty": 2, "price": 40000000},
           {"desc": "Bình FM200 120kg", "qty": 1, "price": 55000000}, {"desc": "Đồng hồ áp lực bình", "qty": 3, "price": 300000},
           {"desc": "Công tắc áp lực", "qty": 3, "price": 600000}]
    D.mark_named_accessories(na_, "Tủ điều khiển | Đầu báo khói | Đầu báo nhiệt | Bình FM200 80kg | Bình FM200 120kg")
    assert na_[0]["acc"] == [1] and na_[0]["acc_k"] == {1: 2}, na_[0]
    assert 4 in na_[2]["acc"] and 4 in na_[3]["acc"], na_[2:4]
    assert na_[5]["acc_pool"] == ([7, 8], 3) and na_[6]["acc_pool"] == ([7, 8], 3), na_[5]
    assert D.price_formula(10000000, None, None, None, None, [("k", 2, 500000)]) == "=10000000+2*500000"
    assert D.price_formula(40000000, None, None, None, None, [("pool", [900000, 1800000], 3)]) == "=40000000+(900000+1800000)/3"
    assert D.price_formula(45, None, None, 26200, None, [("pool", [9, 18], 3)]) == "=(45+(9+18)/3)*26200"
    nb_ = [{"desc": "Tủ điều khiển", "qty": 1, "price": 1}, {"desc": "Ắc quy 12V", "qty": 2, "price": 1}]
    D.mark_named_accessories(nb_, "Tủ điều khiển | Ắc quy dự phòng 12V")
    assert nb_[1].get("acc_of") is None, "BOQ có dòng ắc quy riêng -> không gộp"
    # tỷ giá / hệ số người dùng nhập dạng chữ ở add-in
    assert dien_ncc.plan([snap], None, "X", "16.12", {"rate": "26.200", "mult": "1,69"}, [["x"]]) is not None

    # (16.12.2026) skill chạy ngoài add-in: plan() nhận OpenpyxlGrid + apply_plan ghi giống add-in
    wk = openpyxl.load_workbook(path_k)
    wkv = openpyxl.load_workbook(path_k, data_only=True)
    grids = [chon_gia.OpenpyxlGrid(wk[n], wkv[n]) for n in ("BILL 4.5", "BILL 4.3")]
    PS = dien_ncc.plan(grids, quote_out, "NCC GIẢ", "16.12", {})
    assert sum(len(x["writes"]) for x in PS["sheets"]) == len(p["writes"]) + len(p3["writes"]), "skill và add-in phải cho cùng kế hoạch"
    rep = dien_ncc.apply_plan(wk, PS, "sure")
    sure = [f"{x['sheet']}!{w['addr']}" for x in PS["sheets"] for w in x["writes"] if w["sure"]]
    assert sorted(rep["written"]) == sorted(sure) and rep["labels"], rep
    s45 = wk["BILL 4.5"]
    c0 = s45[ppr[0]["addr"]]
    assert c0.value == "=25000" and c0.number_format == "#,##0" and c0.font.name == "Arial" and not c0.font.bold, (c0.value, c0.number_format)
    lb0 = next(l for l in PS["sheets"][0]["labels"] if ppr[0]["addr"] in l["for"])
    cl = s45[lb0["addr"]]
    assert cl.value == lb0["text"] and cl.font.bold and str(cl.font.color.rgb).endswith("0000FF") and cl.alignment.horizontal == "right", cl.value
    review = [f"{x['sheet']}!{w['addr']}" for x in PS["sheets"] for w in x["writes"] if not w["sure"]]
    assert not any(a in rep["written"] for a in review), "ô cần xem chỉ ghi khi người dùng duyệt"
    rep2 = dien_ncc.apply_plan(wk, PS, "sure")
    assert not rep2["written"] and len(rep2["skipped"]) == len(sure), "chạy lại không ghi đè ô đã có giá"
    return "điền giá NCC OK (%d ô BILL 4.5, %d ô BILL 4.3, %d hạng mục báo giá chưa dùng)" % (len(p["writes"]), len(p3["writes"]), len(unused))


def make_pdf_quote(out="/work/bg_pdf.xlsx"):
    """Báo giá GIẢ LẬP để LibreOffice in ra PDF (thử đọc PDF đầu-cuối: PDF -> pdf.js -> dien_ncc.read_pdf_lines)."""
    q = openpyxl.Workbook()
    s = q.active
    s.title = "BG"
    s["A1"] = "BẢNG BÁO GIÁ (giả lập)"
    for c, v in zip("ABCDEF", ["STT", "Tên hàng hóa", "ĐVT", "SL", "Đơn giá", "Thành tiền"]):
        s[f"{c}3"] = v
    rows = [(None, "Ống PPR PN10", None, None, None, None),
            (1, "DN25", "m", 100, 25000, 2500000),
            (2, "Van cổng DN100", "cái", 2, 1500000, 3000000),
            (3, "Phí vận chuyển", "lô", 1, 500000, 500000),
            (None, "Tổng cộng", None, None, None, 6000000)]
    for i, r in enumerate(rows, start=4):
        for c, v in zip("ABCDEF", r):
            s[f"{c}{i}"] = v
            if c in "EF" and v:
                s[f"{c}{i}"].number_format = "#,##0"
    for c, w in zip("ABCDEF", (6, 30, 8, 8, 14, 16)):
        s.column_dimensions[c].width = w
    q.save(out)
    return out


def check_pdf(pages_json, path_k):
    """PDF thật (LibreOffice in từ make_pdf_quote, pdf.js tách dòng như add-in) -> đọc đúng SL/đơn giá/tổng, khớp BOQ."""
    import dien_ncc
    import chon_gia
    pages = json.loads(pages_json)
    items, info, totals = dien_ncc.read_pdf_lines(pages)
    got = {(round(it["qty"], 2), it["price"]) for it in items}
    assert got == {(100, 25000), (2, 1500000), (1, 500000)}, (got, pages)
    assert any(it["fee"] for it in items) and 6000000 in totals, (items, totals)
    assert dien_ncc.reconcile(items, totals)["ok"] is True
    wf = openpyxl.load_workbook(path_k)
    p = dien_ncc.plan_sheet(chon_gia.OpenpyxlGrid(wf["BILL 4.5"], None), items, "NCC PDF", "16.12")
    assert any(w["value"] == 25000 and w["sure"] for w in p["writes"]), p["writes"]
    return "báo giá PDF đọc đúng (%d hạng mục, tổng khớp)" % len(items)


# ============================================================ GỬI GIÁ (gui_gia.py) – 17.12.2026
def check_gui(path_v, tmp="/work/gui_trap.xlsx", out="/work/gui_out.xlsx"):
    """path_v: khung đã chọn giá + LibreOffice tính lại (có giá trị đã tính). Kiểm: hệ số -> tên file, ROUND, bẫy
    (số gõ tay / công thức không ROUND / ô tô vàng / công thức trỏ INDEX), tạo file gửi: số chết, xóa INDEX + ngoài vùng in."""
    import gui_gia
    from openpyxl.styles import PatternFill
    from openpyxl.comments import Comment
    # tên file theo hệ số WEC
    assert gui_gia.file_name("MIS - DATA - R8 - HS 1.0 - GUI XD.xlsx", "1.14") == "MIS - DATA - R8 - HS 1.14 - GUI XD.xlsx"
    assert gui_gia.file_name("BOQ.xlsx", "1.2") == "BOQ - HS 1.2.xlsx"
    assert gui_gia.hs_text(1.13988) == "1.14" and gui_gia.hs_text(1.0) == "1.0" and gui_gia.hs_text(1.1) == "1.1"
    r = gui_gia.check(path_v, "BOQ_THU - HS 1.0.xlsx")
    assert r["ready"] and r["round_ok"] > 0 and not r["round_bad_count"], r["round_bad"][:3]
    assert r["factors"]["hs"] and "INDEX" in r["work_sheets"], r["factors"]
    assert r["file_name"] == f"BOQ_THU - HS {r['factors']['hs']}.xlsx", r["file_name"]
    assert any(x["name"] == "W_rate" for x in r["factors"]["names"])
    price = [s for s in r["sheets"] if s["price"]]
    assert price, r["sheets"]
    assert any(o["right"] for o in r["outside"]), "khung điền giá nằm ngoài vùng in phải được thấy"
    # bẫy
    wb = openpyxl.load_workbook(path_v)
    ws = wb[price[0]["sheet"]]
    box = gui_gia.pa_box(ws)
    pc = gui_gia.price_cols(ws, box)
    rows = [x for x in gui_gia.item_rows(ws, box, pc) if gui_gia.ROUND_RE.match(str(ws.cell(x, pc["mat"]).value or ""))]
    a, b, c = rows[0], rows[1], rows[2]
    ws.cell(a, pc["mat"]).value = 123456                                         # số gõ tay
    ws.cell(b, pc["lab"]).value = f"={L(pc['lab'] + 7)}{b}*1.1"                 # công thức không ROUND
    ws.cell(c, 2).fill = PatternFill("solid", fgColor="FFFFFF00")              # tô vàng lẻ
    ws.cell(c, 2).comment = Comment("BOQ r8: sửa mô tả", "TPM")
    wb.save(tmp)
    t = gui_gia.check(tmp, "x.xlsx")
    kinds = {x["addr"].split("!")[1]: x["kind"] for x in t["round_bad"]}
    assert kinds.get(f"{L(pc['mat'])}{a}") == "số gõ tay" and kinds.get(f"{L(pc['lab'])}{b}") == "công thức không ROUND", kinds
    assert not t["ready"]
    assert any(x["addr"].endswith(f"!B{c}") and x["new"] == "none" and x["note"] for x in t["fills"]), t["fills"][:5]
    try:
        gui_gia.finalize(tmp, out, {}, "x.xlsx")
        raise AssertionError("còn ô chưa ROUND mà vẫn tạo file gửi")
    except ValueError as e:
        assert "ROUND" in str(e)
    # tạo file gửi từ bản sạch
    d = gui_gia.finalize(path_v, out, {}, "BOQ_THU - HS 1.0.xlsx")
    assert d["values"] == r["round_ok"] and d["sheets_deleted"] == ["INDEX"], d
    assert d["left"]["bad_count"] == 0 and d["left"]["outside_cells"] == 0, d["left"]
    g = openpyxl.load_workbook(out)
    gv = openpyxl.load_workbook(path_v, data_only=True)
    assert "INDEX" not in g.sheetnames and "W_rate" not in g.defined_names
    w2 = g[price[0]["sheet"]]
    assert w2.max_column == box[2], (w2.max_column, box)
    for x in rows[:20]:
        for col in (pc["mat"], pc["lab"]):
            v = w2.cell(x, col).value
            assert isinstance(v, (int, float)) and v == gv[price[0]["sheet"]].cell(x, col).value, (x, col, v)
    # H/I/J vẫn công thức (không đổi thành số)
    assert any(isinstance(w2.cell(rows[0], k).value, str) and w2.cell(rows[0], k).value.startswith("=") for k in range(pc["lab"] + 1, box[2] + 1))
    # giữ màu ô có ghi chú khi người dùng chọn
    wb = openpyxl.load_workbook(path_v)
    wb[price[0]["sheet"]].cell(c, 2).fill = PatternFill("solid", fgColor="FFFFE699")
    wb[price[0]["sheet"]].cell(c, 2).comment = Comment("sửa đổi", "TPM")
    assert any(f[0] == f"B{c}" for f in gui_gia.fill_plan(wb[price[0]["sheet"]], box, pc))
    assert not any(f[0] == f"B{c}" for f in gui_gia.fill_plan(wb[price[0]["sheet"]], box, pc, keep_noted=True))
    return (f"gửi giá: HS {r['factors']['hs']} -> tên file, {r['round_ok']} ô ROUND -> số chết, bắt 2 ô chưa ROUND + ô tô vàng, "
            f"xóa INDEX + {d['cells_removed']} ô ngoài vùng in, soát lại 0 công thức trỏ ra ngoài")
