---
name: "khung-boq"
description: "Dựng khung LÀM GIÁ MEP theo chuẩn WEC (mẫu MIS-MC-BOQ / PROJECT-BOQ-DATA VER1) trên file BOQ form Chủ đầu tư - hỏi thông tin dự án và hệ số, phân loại sheet MEP, xin xác nhận trước khi xóa sheet không thuộc MEP, chèn cột KL WEC và Thành tiền WEC, vùng báo giá NCC, sheet RATE (chỉ tạo khi người dùng chọn có), gán mã vật tư theo INDEX, sheet INDEX tổng hợp giá vốn và lợi nhuận."
---

# Làm giá MEP theo chuẩn WEC (mẫu MIS / PROJECT-BOQ-DATA)

Dùng khi Học (hoặc team Tender MEP – WEC) đưa một file BOQ mời thầu (form CĐT) và muốn dựng file làm giá giống file mẫu **MIS-MC-BOQ – DATA – HS 1.0** và mẫu mới **PROJECT – BOQ – DATA – DDMMYY – VER1** (có sheet INDEX chuẩn mã mới + sheet RATE): chỉ làm cho hạng mục MEP, công thức minh bạch, trình ban lãnh đạo được.

**Tự động hoàn toàn:** Bước 0 tự chép mã nguồn đi kèm trong thư mục `scripts/` của chính skill này (không phụ thuộc skill nào khác, không hỏi người dùng), rồi chạy tiếp Bước 1 trở đi.

> **DÙNG CHUNG MÃ VỚI ADD-IN EXCEL "TPM Tender MEP"** (repo GitHub `phuon140100/tpm-tender-mep`). Add-in chạy CHÍNH các file trong `scripts/` này (qua Pyodide), nên: (1) mọi quy tắc tạo khung phải nằm trong `scripts/*.py`, không chỉ viết trong SKILL.md; (2) khi sửa quy tắc: sửa `scripts/`, cập nhật SKILL.md này cho khớp, thêm phép thử vào `tests/checks.py`, chạy `cd tests && npm test` (phải 0 lỗi) rồi đẩy lên GitHub – add-in tự dùng bản mới khi mở lại. Xem `CLAUDE.md` ở gốc repo.

## 1. Phương pháp làm giá của file mẫu (bắt buộc giữ nguyên logic)

Mỗi dòng hạng mục MEP có 4 tầng:

| Tầng | Cột | Ý nghĩa |
|---|---|---|
| Nộp CĐT (vùng in) | STT · Mô tả · ĐVT · **KL CĐT** · **KL WEC** · Đơn giá VT · Đơn giá NC · Tổng · **Thành tiền (KL CĐT)** · **Thành tiền WEC** · Ghi chú | Form CĐT + 2 cột WEC chèn thêm |
| Giá chọn | MAT_SEL, LAB_SEL | giá đã nhân hệ số mua |
| Nguồn giá | MAT/LAB **FROM RATE SHEET** (lấy từ sheet RATE), SUPP1..7, SUBC1, SUBC2, SUBC3 | giá chọn ở RATE + báo giá NCC / thầu phụ theo dòng |
| Mã | RATE ROW + Code2_Mat (CHỈ khi có sheet RATE) · Code1_Sys · Code3 (hệ số) · FOR SUMIF (VT, NC) | để tra RATE và tổng hợp theo mã trong INDEX |

Chuỗi công thức (đúng như file MIS / VER1):

- Đơn giá VT nộp = Giá NCC chọn × Hệ số mua(mã) × W_rate
- Đơn giá NC nộp = Giá NC thầu phụ chọn × PRE × W_rate
- W_rate = W Rate × W-PRELIM (mặc định 1,17 × 1,03 = 1,2051). *(File mẫu VER1 chỉ có W Rate = 1; NTP 1,15 · WEC 1,04 · PRE 1,06 – đó là số setup của file mẫu, KHÔNG phải mặc định của skill; chỉ dùng khi người dùng yêu cầu.)*
- Hệ số mua theo mã (cột SELECT trong INDEX): **WEC** (WEC mua trực tiếp: tủ điện hạ thế, đồng hồ điện, đèn, máy phát, bơm cấp thoát nước, bồn nước, AHU/PAU/FCU/Chiller/Tower/quạt, hạng mục xây dựng ECIV/PCIV/MCIV/FCIV/MVCIV, hố ga…); **PRE×NTP** (thầu phụ mua vật tư); **PRE** (chi phí, T&C, xin phép, hệ thống KHÁC như TBVS, thang máy, hồ bơi, tưới cây, bảo hành…); **1** = không nhân (dòng PRELIM). Danh sách mã + hệ số chuẩn nằm trong `codelib.py` (lấy từ INDEX của VER1) – KHÔNG tự nghĩ hệ số cho mã.
- Thành tiền = KL × Tổng đơn giá; Thành tiền WEC = KL WEC × Tổng đơn giá.
- INDEX: SUMIF theo mã trên mọi sheet MEP → tổng VT/NC/Tổng theo mã, so với lần nộp trước (chênh lệch), đơn giá đồng/m², rồi khối phân tích: Prelim = Tổng × (W-PRELIM − 1); Giá gốc = Tổng / W Rate; Lợi nhuận gộp, % LN gộp, % Head Office (2,5%), % LN thuần. Thêm dòng đối soát "Tổng theo mã − Tổng Bill" phải ≈ 0.
- Bảng tổng hợp: giữ nguyên form CĐT, chèn cột "THÀNH TIỀN WEC (MEP)" NGAY SAU cột THÀNH TIỀN và TRƯỚC cột GHI CHÚ (chèn cột thật: GHI CHÚ dịch sang phải, công thức/merge/vùng in remap theo); toàn bộ cột này (tiêu đề, dữ liệu, dòng tổng) CHỮ XANH DƯƠNG, còn fill/viền/căn lề COPY y hệt ô cột THÀNH TIỀN (không tô màu riêng). **Mỗi dòng trỏ tới một sheet MEP: ô WEC tự gán công thức `='SHEET'!{cột Thành tiền WEC}{dòng TỔNG CỘNG của sheet đó}`** (như cách ô THÀNH TIỀN bên cạnh trỏ giá tổng), không để trống; kể cả khi ô THÀNH TIỀN của CĐT trỏ lệch cột hoặc lệch dòng (do CĐT chèn/xóa dòng sau khi lập) thì cột WEC vẫn trỏ đúng dòng TỔNG CỘNG, ô CĐT giữ nguyên và chỉ ghi cảnh báo vào log. Sheet tổng hợp cấp trên (VD BANG TONG HOP) trỏ sang cột WEC của sheet tổng hợp cấp dưới. **Ô tiêu đề THÀNH TIỀN của CĐT gộp nhiều hàng (VD C9:C10) → ô tiêu đề THÀNH TIỀN WEC gộp đúng các hàng đó** (chốt 15.12.2026 – lỗi cũ: chỉ hàng trên có nền, hàng dưới trắng, BOQ MIS sheet Summary).

### 1a. Bố cục workbook (chuẩn chốt 31.10.2026 theo file HS 1.0 người dùng đã chỉnh tay)
- **Vùng làm việc CÁCH FORM CĐT ĐÚNG 1 CỘT: form A:L (sau khi chèn 2 cột WEC) → đệm M → vùng làm việc bắt đầu cột N**, luôn cố định, không phụ thuộc dữ liệu rải rác bên phải. Ô dấu "…"/"..." ở hàng số cột (K9/L9) bị bỏ. **Ghi chú/ô lạ của CĐT nằm ngoài form** (VD "Nhà thầu xin vui lòng lưu ý…", "Bổ sung", "TCQ-04"): **GIỮ NGUYÊN tại chỗ** (dời theo cột chèn) cùng định dạng, màu chữ, liên kết; **hình ảnh/logo** (VD logo đơn vị QS) cũng giữ và dời theo cột (chốt 15.12.2026 – trước đây bị gỡ mất). Chỉ ô rơi vào **vùng điền giá** (cột vùng làm việc, từ hàng tiêu đề trở xuống) hoặc ô vùng làm việc đã dùng (hàng hệ số 1–2) mới dời ra **sau vùng làm việc, cùng dòng** (không thêm tiêu đề cột). **KHÔNG tạo cột ghi chú mới** (cột "GHI CHÚ CỦA CĐT" từng được tạo ra là cột thừa, người dùng yêu cầu bỏ; vùng làm việc kết thúc ở cột AJ, không có cột nào sau đó); nội dung lưu nguyên vào log (`cdt_notes`: sheet, dòng, cột gốc, nội dung) để tra lại, file CĐT gốc vẫn giữ nguyên. (Từng sai: lấy cột xa nhất của ghi chú làm mốc nên vùng làm việc bị đẩy tới cột AB.)
- **INDEX rồi RATE nằm ở CUỐI workbook** (cfg `"index_position": "end"` – mặc định; `"front"` = đặt sau BANG TONG HOP như bản cũ).
- **Form CĐT tiếng Anh / KL chia khu (chốt 14.12.2026, gặp ở BOQ thật):**
  - Nhiều cột QUANTITY (VD D:H = BOH/ML/SPA/HSK/INF, I = `=SUM(D:H)`): cột KL = cột QUANTITY **ngoài cùng bên phải trước cột đơn giá** (cột tổng); KL WEC chèn ngay sau cột tổng, các cột khu giữ nguyên.
  - Tiêu đề 2 hàng (RATE → MATERIAL/LABOUR/TOTAL ở hàng dưới): dòng dữ liệu đầu = hàng tiêu đề + 2. Cột "ITEM" = STT.
  - Tên sheet không nói hệ (VD "03. Telecom", "04. P&D"): đọc tiêu đề in trong sheet (A7/A8 "HỆ THỐNG ĐIỆN NHẸ"…); từ khóa thêm: telecom/viễn thông → ELV, P&D/drainage/water supply → P.
  - Sheet tổng hợp = có công thức trỏ sheet khác ở **phần thân** (bỏ hàng 1–6 chép tiêu đề `=Summary!$A$1`) hoặc tên SUMMARY/TỔNG HỢP; "Preamble" (hướng dẫn giá) KHÔNG phải tổng hợp.
  - Dòng tổng của sheet: "TỔNG CỘNG…" hoặc "TOTAL OF … (EXCL. VAT)", "GRAND TOTAL", "TOTAL CARRIED TO…". Thành tiền WEC ở dòng tổng luôn `=SUBTOTAL(9,<cột WEC><dòng đầu>:<trước dòng tổng>)`; nếu SUBTOTAL/SUM của CĐT bỏ sót dòng hạng mục → cảnh báo (ô CĐT giữ nguyên).
- **Form GỘP NHIỀU HỆ trong 1 sheet / có sẵn KL nhà thầu (chốt 15.12.2026, gặp ở BOQ GO! Pleiku – sheet "B5 MEP"):**
  - **Nhiều sheet chung 1 tiêu đề "HỆ THỐNG CƠ ĐIỆN / MEP SYSTEM", hệ chỉ nằm ở TÊN SHEET** (chốt 15.12.2026, BOQ MIS: B10.3.1-Elec, B10.3.2-ELV, B10.3.3-PL, B10.3.4-ACMV, B10.3.5-FF-FA): khi dò hệ, bỏ cụm "cơ điện / MEP / M&E" chung trước (lỗi cũ: chữ "điện" trong "cơ điện" làm MỌI sheet thành hệ E). Tiêu đề chỉ nói cơ điện chung → đọc hệ từ tên sheet (từ khóa hệ + viết tắt: Elec/EL → E, ELV/ICT/TEL → ELV, PL/PLB → P, ACMV/MVAC/AC → MVAC, FF/FA/FP/FPS → F); tên sheet cũng không nói hệ (VD "Int MEP", "Ext MEP") → AUTO.
  - Sheet tên/tiêu đề có `MEP`, `MEPF`, `M&E`, `CƠ ĐIỆN` mà không nói 1 hệ cụ thể → MEP, mã hệ **AUTO** = tự nhận hệ theo **từng mục**: tiêu đề mục có STT chữ (A.1, B.1, I, II, I.1…) khớp từ khóa hệ → các dòng bên dưới thuộc hệ đó; tiêu đề mục con có STT là công thức (VD "Cable for ACMV system" trong mục Điện) KHÔNG đổi hệ; mục lớn A/B/C/D đặt lại (chưa rõ hệ → MIX). Báo số dòng theo hệ trong log. Người dùng vẫn có thể chọn 1 hệ cố định ở bước 3. Từ khóa thêm: sewage/xử lý nước thải/LPG/khí gas → P; "preliminar"/chi phí chung → không MEP.
  - **Sheet KHÔNG phải MEP nhưng có MỤC MEP bên trong** (VD hạ tầng "C. STORM DRAINAGE SYSTEM", đấu nối "F. SUPPLY CONNECTION / G. SEWAGE CONNECTION", Totem "C. MEP WORKS", tạm tính "A. PROVISIONAL SUM (FOR CHANGING FIRE PROTECTION)"): kind LAN_MEP, mã hệ **PART** – mặc định đề xuất dựng khung (người dùng xác nhận ở bước 3). CHỈ dòng thuộc mục MEP (từ tiêu đề mục MEP tới mục lớn kế tiếp không phải MEP) có khung giá; phần kết cấu/san lấp/cảnh quan giữ nguyên. Ô **"TỔNG PHẦN MEP – WEC / – CĐT"** ở dòng tổng của sheet (vùng làm việc) = SUBTOTAL các đoạn mục MEP; INDEX và cột THÀNH TIỀN WEC của Summary lấy ô này (không lấy tổng cả sheet). Mục MEP = tiêu đề có STT chữ (mục lớn 1 chữ cái hoặc có SUBTOTAL) khớp từ khóa hệ; bỏ "diện tích/diễn giải" khi dò chữ "điện"; sheet Preliminary/chi phí chung không xét.
    **Phân cấp mục (chốt 15.12.2026, BOQ MIS "B8-In Civil"):** cấp theo STT – `E` = 1, `E.6` = 2, `g` (chữ thường) = 3, `b.1` = 4. Một tiêu đề chỉ có hiệu lực tới tiêu đề CÙNG CẤP hoặc cấp cao hơn kế tiếp (lỗi cũ: "B.7 Mương thoát nước mưa" kéo hệ P xuống cả B.8, B.9; "d. Đoạn hàng rào sát Trạm XLNT" kéo hệ P tới hết mục E). Tiêu đề là **công việc xây dựng** (công tác cọc/đất/bê tông/ván khuôn/cốt thép/hoàn thiện, kết cấu, BTCT, hàng rào, mương, bệ máy, bể nước/bể tự hoại, bồn dầu, mái che, nhà bảo vệ, cống BTCT…) → cả mục và mọi mục con KHÔNG dựng khung, kể cả khi nhắc tên hệ như vị trí. Trong mục MEP, mục con sâu nhất nói hệ quyết định hệ (E.6 Trạm XLNT: a–f công tác xây dựng bỏ; g điện hạ thế = E, h thông gió = MVAC, i thoát nước = P, j WWTP = P). Đoạn chỉ có dòng tiêu đề (không hạng mục) không đưa vào TỔNG PHẦN MEP.
  - **Thiết bị vệ sinh là MEP – mã SANT** (chốt 15.12.2026, BOQ GO! Pleiku "B4 ID" mục "F. SANITARY WARE & ACCESSORIES"): mục thiết bị vệ sinh nằm trong sheet nội thất/kiến trúc vẫn là mục MEP (hệ P). MỌI dòng trong mục đó (xí, lavabo, tiểu, vòi, gương, hộp giấy, máy sấy tay, tay vịn, bàn đá lavabo, vách ngăn WC…) gán mã **SANT**; chỉ phễu thu sàn giữ **FDRD**. Từ khóa EN cũng nhận SANT ở mọi sheet: sanitary, wash basin, water closet, urinal, faucet, mirror, grab bar, soap/paper holder, hand dryer, bidet, lavatory.
  - **Tiêu đề 2 hàng song ngữ** (hàng 9: No|Description|Diễn giải|Unit|Quantity|Contractor's Quantity|Unit Rate|Amount|Remark; hàng 10: Stt|Đơn vị|Khối lượng|…|Material|Labor|Transportation|Total|Thành tiền|Ghi chú): hàng trên là tiêu đề chính, hàng dưới là hàng phụ, dữ liệu từ hàng +2. Hai cột mô tả (EN + VN) → `desc` + `desc2`; dò mã trên cả hai. Ô công thức không dùng để đoán cột mô tả.
  - **Form CÓ SẴN cột KL nhà thầu** ("Contractor's Quantity" / "Khối lượng Nhà thầu"): dùng cột đó làm KL WEC, **KHÔNG chèn cột KL WEC / Thành tiền WEC**; giữ nguyên công thức KL nhà thầu của form (chữ xanh). Thành tiền (form) = `=N(<KL nhà thầu>)*<Tổng>` và chính là Thành tiền WEC; FOR SUMIF dùng `N(<KL nhà thầu>)`.
  - **Cột Vận chuyển (Transportation)**: Tổng = VT + NC + Vận chuyển; khung không điền ô vận chuyển (người làm giá nhập).
  - Ô ĐVT ghi "Note"/"Ghi chú" không phải dòng hạng mục.
  - **Dòng tổng bill không có chữ TOTAL** (VD "BILL NO. 5- MEP WORKS" = `SUBTOTAL(9,L11:L2481)`): lấy dòng thấp nhất có SUBTOTAL/SUM ở cột Thành tiền cộng từ đầu bảng.
  - Sheet tổng hợp cột "Amount / Tổng cộng (VND)", ghi chú "Remarks" đều nhận; liên kết dạng `=+'B5 MEP'!L2482` cũng nhận.
  - **RATE – mô tả chỉ có kích thước** ("DN80", "Ø 6.4", "300x300"): khóa RATE = `<tiêu đề nhóm phía trên> – <mô tả>` (công thức RATE ROW trỏ cả 2 ô) để ống HDPE DN80, van cổng DN80… là các dòng giá RIÊNG, không gộp chung 1 giá.
- **Ô Thành tiền CĐT ghi CHỮ (chốt 15.12.2026 – đối chiếu file làm bằng skill BOQ Bãi Nồm):**
  - **Loại trừ** ("Excluded", "by Civil", "by others", "N/A", "Not included", "Loại trừ", "Không bao gồm", "do … thực hiện"): KHÔNG phải dòng hạng mục – không dựng khung giá, không kẻ ô vùng làm việc; chép nguyên chữ sang Thành tiền WEC (VD bệ móng thiết bị, hố ga, hố đồng hồ nước "Excluded / by Civil").
  - **"Rate only, no total amount"** (chỉ báo đơn giá): VẪN dựng khung đơn giá (VT, NC, Tổng, vùng làm việc), GIỮ NGUYÊN chữ ở Thành tiền CĐT và Thành tiền WEC, KHÔNG có công thức FOR SUMIF (không cộng vào INDEX). Chữ khác lạ: xử lý như "Rate only" + cảnh báo trong log.
- **Freeze panes mọi sheet BILL = `A{first_data_row}` (A10)** để khóa các hàng tiêu đề 1–9; bỏ freeze lệch của form CĐT (K10, A430, K441…). Đặt freeze bằng `set_freeze()` (xóa pane + selection cũ trước) – nếu để openpyxl giữ selection cũ của form CĐT, Excel báo file hỏng "Repaired Records: View" và add-in không mở được file kết quả (chốt 14.12.2026).
- Cột vùng làm việc theo thứ tự: MAT_SEL, LAB_SEL, MAT_SRC, LAB_SRC, S1..S7, SUBC1 (2 cột), SUBC2 (2 cột), SUBC3 (2 cột), RATE_ROW, CODE, CODE2, FACTOR, SUM_MAT, SUM_LAB (36 cột tính từ cột A đến AN khi form có vùng in A:M). **Không còn cột "Lần nộp trước" trong BILL** (phần so sánh lần nộp nằm ở INDEX); đơn giá cũ có sẵn trong form CĐT, nếu có, bị thay bằng công thức và được ghi vào log cảnh báo.
- **Tiêu đề hàng 7 phải MERGE 2 ô (MAT rate + LABOR) cho mọi cụm đôi**: UNIT RATE SELECTED (N:O), FROM RATE SHEET (P:Q), SUBC1, SUBC2, SUBC3, FOR SUMIF; các cột đơn (SUPP1..7, RATE ROW, Code1_Sys, Code2_Mat, Code3_SELECT) không merge. Bố cục thực tế: N:O UNIT RATE SELECTED · P:Q FROM RATE SHEET · R..X SUPP1..7 · Y:Z SUBC1 · AA:AB SUBC2 · AC:AD SUBC3 · AE RATE ROW · AF Code1_Sys · AG Code2_Mat · AH Code3_SELECT · AI:AJ FOR SUMIF (có RATE). **Không tạo sheet RATE: BỎ cột RATE ROW và Code2_Mat** → AE Code1_Sys · AF Code3_SELECT · AG:AH FOR SUMIF (chốt 15.12.2026). Cột Code3_SELECT (Hệ số): số dạng `0.000`, chữ đen thường, **canh giữa**, kẻ ô như dòng hạng mục.
- **Định dạng khung (chốt 18.11.2026, lỗi từng gặp ở dự án Harbor View – KHÔNG được lặp lại):**
  1. **MERGE đủ mọi cụm tiêu đề đôi** ở hàng tiêu đề chính: UNIT RATE SELECTED, FROM RATE SHEET, SUBC1, SUBC2, SUBC3, FOR SUMIF; kẻ viền cho CẢ HAI ô của cụm (ô phụ trong vùng merge cũng phải có viền).
  2. **Kẻ khung ĐEN cho TOÀN BỘ vùng làm việc** từ hàng tiêu đề đến dòng TỔNG CỘNG, kể cả dòng nhóm, tổng phụ và ô trống – không được để chỗ kẻ chỗ chưa; 2 cột WEC trên form (KL WEC, Thành tiền WEC) cũng phải có viền như ô CĐT bên cạnh. (Mã: `border_all` trong build_pricing.py.)
  3. **Mọi cột vùng làm việc RỘNG ĐỀU nhau** (chốt 15.12.2026): một độ rộng chung đủ để tiêu đề 1 cột dài nhất (Code3_SELECT, Dòng trong RATE, nhãn hệ số hàng 1, tên NCC) nằm trên **1 dòng, không xuống dòng** (chữ đậm ≈ 1,2 × số ký tự + 3; tối thiểu 14, tối đa 22 – dài hơn 22 mới xuống dòng); tiêu đề merge 2 cột tính theo tổng 2 cột. Hàng tiêu đề phụ cao tối thiểu 30.
  4. **Không tạo cụm "LẦN NỘP TRƯỚC" trong BILL** (phần so sánh lần nộp nằm ở INDEX); thay vào đó có SUBC3. **Không có ô Hệ số giá TK** (bỏ 15.12.2026).
  5. Kiểm tra sau khi dựng: duyệt mọi ô vùng làm việc xem có ô thiếu viền, cụm tiêu đề nào chưa merge, cột nào hẹp hơn chữ.
- **Sheet không thuộc MEP phải xóa qua `delete_sheets` của skill** (không xóa tay trong Excel): skill dọn sạch công thức INDEX/tổng hợp trỏ sang sheet đó, còn xóa tay để lại `#REF!` (từng gặp ở INDEX!C194/C196 sau khi xóa tay BILL 4.2). Ứng viên xóa mặc định người dùng đã xóa ở dự án 2664: "KIẾN TRÚC VÀ HOÀN THIỆN" (BILL x.2), "CÔNG TÁC ID" (BILL 5.9), "GIAO THÔNG" (BILL 8.3) – gợi ý trong câu hỏi xóa sheet, vẫn phải được người dùng chọn rõ ràng mới đưa vào `delete_sheets`.

### 1b. Chuẩn mã INDEX (đúc kết từ VER1)
- Nhóm cấp 1 = chữ cái **A–G** (A CHI PHÍ CHUNG · B HỆ THỐNG ĐIỆN [I Trung thế · II Thiết bị điện hạ thế · III Vật tư điện] · C ĐIỆN NHẸ [I Thiết bị · II Hạng mục phụ trợ] · D CẤP THOÁT NƯỚC · E HVAC · F PCCC · G HỆ THỐNG KHÁC); nhóm cấp 2 = số La Mã I/II/III (Phần thiết bị / Phần cơ). Mã không có nhóm cha ngoài thư viện rơi vào nhóm **H – MÃ MỚI**.
- STT là công thức sống `=IF(C7<>0,COUNTA($C$5:$C7),"")`; các dòng nhóm dùng SUBTOTAL tự tính phạm vi (VER1 gõ tay nên sai phạm vi nhiều chỗ – ví dụ nhóm B/III bỏ sót 2 dòng).
- **Mã phải DUY NHẤT** trong INDEX: SUMIF theo mã sẽ cộng đôi nếu mã xuất hiện hai dòng (VER1 trùng `TCE`, `TOWER`; thư viện đã giữ bản đầu). Không để dấu cách thừa trong mã (VER1 có `CCTV `). `build_pricing.py` cảnh báo khi phát hiện mã trùng.
- Mã riêng theo hệ để không lẫn: ống luồn `ELVCONDPVC/PCONDPVC/MCONDPVC/FCONDPVC` (+HDPE), cáp `CABE/CABP/CABM/CABF` (E dùng `CABB/CABS`), sleeve `ESLEE/PSLEE/MSLEE/FSLEE/MVSLEE`, xây dựng `ECIV/ELVCIV/PCIV/MCIV/FCIV/MVCIV`, đào lấp `DDE/DDP/DDF/DDMV`, vật tư phụ `SUBE/SUBELV/SUBP/SUBM/SUBF/MVSUB`, T&C `TCE/TCELV/TCP/TCM/TCF`, phí đấu nối `MVFEE/EFEE/ELVFEE/PFEE/FFEE`.
- Mã HVAC chia Chiller (`CHAIRC, TOWER, CHPUMP, CHTANK, CHEQUIP, CHVAL, CHWP, CHINSU`) / VRV-FCU (`AIRC, FCU`) / gió (`VCD` van gió, `MFD` van gió chống cháy, `FAN` quạt thông gió, `FANEI` quạt tạo áp/hút khói, `PICVVAL` van PICV, `LOUVER`, `AIRPBOX`, `DUCT, DUCTEI, FDUCT, MINOX`). PCCC: `PFEX` bình cầm tay, `FHYDR` trụ, `FCABINET` tủ/cuộn vòi, `FM200`, `FGI`, `FHDPE`. Cấp thoát nước: `ACCUM, PDB, PSTK, PGANG, PINOX`. Khác: `WTS` (XLNT), `EVC`, `GAS`, `COM`, `WARRE/WARRP/WARRM/WARRF` (bảo hành).
- Hệ số đổi so với thư viện MIS cũ (đã áp dụng trong `codelib.py`): MVPANEL WEC→PRE×NTP; MVCIV/ECIV/PCIV/MCIV/FCIV PRE×NTP→WEC; EM, TANK, FAN PRE×NTP→WEC; MH PRE→WEC; SANT WEC→PRE; LIFT 1→PRE; ISEPTIC, IRRIGATION, SWIMMING, FEATURE PRE×NTP→PRE.
- Cột phụ của INDEX (VER1): `ĐƠN GIÁ ĐỒNG/m²` (= Tổng / GFA, nhập GFA ở ô Q2), bảng theo dõi tiến độ theo mã `SCOPE OF WORK · TCQ 01 · TCQ 02 · WORK COMPLETION CHECK LIST (DESIGN, SEPARATE THE FILE, SEND FILES, QTY, DATA, ENTER PRICE) · ANALYSIS · NOTE` (cột R–AB; MẶC ĐỊNH TẮT – người dùng không dùng, chỉ bật khi yêu cầu bằng `"index_tracker": true`).

### 1c. Sheet RATE – bảng giá dùng chung (nhập nhanh, không nhập lại) – CHỈ TẠO KHI NGƯỜI DÙNG CHỌN CÓ ở Bước 2 (`rate_sheet: true`); chọn Không thì KHÔNG tạo sheet RATE (`rate_sheet: false`)
Mục đích: cùng một vật tư xuất hiện ở nhiều Bill/tòa (VD ống DN100 ở Hầm, Tháp A, D, C) chỉ nhập giá **một lần** ở RATE; mọi dòng BILL có cùng mô tả (hoặc cùng khóa giá) tự lấy giá. Cấu trúc đúc kết từ VER1 (cột cố định để mọi công thức trỏ đúng):

| Cột RATE | Nội dung |
|---|---|
| A No · B Description · C UNIT · D Số dòng dùng · E Remark | mỗi **mô tả duy nhất** (theo từng hệ) một dòng |
| F **CODE 1** | mã INDEX (autocode điền sẵn, chữ xanh – sửa tại đây thì mọi dòng BILL cùng mô tả đổi theo) |
| G **CODE 2** · H **CODE 3** | khóa vật liệu/quy cách. Mặc định G = `M00001…` (mỗi dòng một khóa riêng). **Muốn hai mô tả khác nhau dùng chung giá → gõ cùng G (và H)** |
| I **CODE VLOOKUP** `=F&G&H` | khóa giá; giá lấy theo khóa này, **dòng đầu tiên của khóa là dòng "chủ"** (các dòng sau cùng khóa tô xám ở J:K) |
| J,K **ĐƠN GIÁ CHỌN** (VT, NC) | người làm giá TỰ gõ số hoặc trỏ ô (VD `=L10`, `=Q10`); skill KHÔNG đặt công thức tự chọn (MIN/ưu tiên…) |
| L–P NCC1–5 (VT) · Q–V NTP1–3 (VT, NC) | báo giá nhà cung cấp / thầu phụ theo từng mô tả |
| W Hệ · X KEY (ẩn) | `X = LEFT(TRIM(B),200)&"|"&W` – khóa tra cứu |

Chuỗi liên kết ở mỗi dòng BILL (chế độ `rate_sheet: true`, mặc định):
1. `RATE ROW` = `MATCH(<mô tả đã thoát * ? ~, LEFT 200>&"|HỆ", RATE!X:X, 0)`
2. `Code1_Sys` = `INDEX(RATE!F:F, RATE ROW)` → hệ số `Code3` = `VLOOKUP(Code1, INDEX!$C$5:$M$400, 10, 0)`
3. `Code2_Mat` = `INDEX(RATE!I:I, RATE ROW)` (khóa giá)
4. `FROM RATE SHEET (MAT/LAB)` = `INDEX(RATE!J:J / K:K, MATCH(Code2_Mat, RATE!I:I, 0))` (là công thức nhưng 2 cột giá MAT rate / LABOR rate luôn hiển thị CHỮ XANH DƯƠNG; ô tiêu đề FROM RATE SHEET MERGE 2 ô ngang qua 2 cột này)
5. `MAT_SEL = FROM RATE SHEET × Code3`, `LAB_SEL = FROM RATE SHEET × PRE` … phần còn lại như mục 1.
Cột SUPP1..7/SUBC vẫn giữ trong BILL để báo giá riêng theo dòng; chọn giá thật vẫn ở RATE!J:K.

**Quy tắc / bẫy đã gặp khi đối chiếu VER1 (không được lặp lại):**
- VER1 viết `AG = VLOOKUP(B, RATE!C:J, 8, 0)` (tra theo cột ĐVT, trả về cột Đơn giá chọn) và `AH = VLOOKUP(AF, INDEX!$C$5:$L$179, 11, 0)` (cột 11 vượt vùng C:L → #REF!; BILL 2/5 còn dùng vùng tương đối `INDEX!C11:L180`). Công thức đúng: tra theo mô tả, trả cột I của RATE; hệ số = `VLOOKUP(mã, INDEX!$C$5:$M$400, 10, 0)`.
- **VLOOKUP/MATCH không tra được chuỗi > 255 ký tự (#VALUE!)** – mô tả hạng mục "Chi phí hoàn thiện toàn bộ hệ thống XLNT…" dài hơn 255 → dùng khóa rút gọn LEFT 200.
- MATCH với văn bản hiểu `* ? ~` là ký tự đại diện → công thức đã `SUBSTITUTE` thoát chúng; mô tả có xuống dòng giữ nguyên (TRIM của Excel chỉ gộp dấu cách).
- Cùng mô tả nhưng khác hệ (VD ống luồn PVC ở sheet điện và điện nhẹ) cần mã khác nhau → khóa có thêm `|HỆ`, mỗi hệ một dòng RATE.
- Mô tả CĐT sửa chữ / dòng mới thêm vào BILL mà RATE chưa có → `#N/A` (có chủ đích để buộc bổ sung): thêm dòng vào cuối RATE (copy dòng cuối, đổi B, W, F) rồi kéo công thức cột X; ô F không có trong INDEX tô hồng.
- Mô tả trùng ĐVT khác nhau / mã khác nhau trong cùng hệ được ghi cảnh báo ở cột Remark và log.
- Nhập nhanh: lọc theo F (mã) hoặc B, dán báo giá NCC vào L:P, rồi ở J:K trỏ `=L…`; ô J tô hồng = đã có báo giá mà chưa chọn giá. Muốn nhiều mô tả cùng giá: gõ trùng G/H.

### 1d. Hệ số giá TK (HS_TK) – ĐÃ BỎ (chốt 15.12.2026)
- Người dùng yêu cầu bỏ: khung KHÔNG tạo ô "Hệ số giá TK" trên BILL, không có INDEX!P1:P2, không có tên `HS_TK` (file cũ có name HS_TK thì xóa). SUPP7 là cột báo giá thường, tiêu đề "SUPP7". Không hỏi hệ số này ở Bước 2.

## 2. Quy trình

### Bước 0 – Chuẩn bị công cụ (TỰ ĐỘNG, không hỏi người dùng)
Nếu thư mục `mep_pricing/` trong thư mục làm việc chưa có đủ 4 file `autocode.py`, `codelib.py`, `build_pricing.py`, `inventory.py`:
1. Skill này đã đóng gói sẵn đủ 4 file trong thư mục `scripts/` (cùng cấp với SKILL.md): `autocode.py`, `codelib.py`, `inventory.py`, `build_pricing.py`. Tạo `mep_pricing/` trong thư mục làm việc rồi chép nguyên 4 file đó vào (thư mục gốc skill = nơi chứa file SKILL.md này), ví dụ: `mkdir -p mep_pricing && cp "<thư mục skill>/scripts/"*.py mep_pricing/`.
2. KHÔNG gọi skill `wec-mep-pricing-code-1` / `wec-mep-pricing-code-2` (không cần). Không viết lại mã từ trí nhớ; nếu không tìm thấy `scripts/` thì báo người dùng đính kèm 4 file.
3. Kiểm tra: `python -c "import sys; sys.path.insert(0,'mep_pricing'); import autocode, codelib, build_pricing, inventory; print('OK', len(codelib.LIB))"` phải in `OK` (không lỗi cú pháp). Nếu thiếu `openpyxl` thì `pip install openpyxl --break-system-packages`.
Sau đó sang Bước 1 ngay. Kiểm tra công thức bằng LibreOffice (`soffice --headless --convert-to xlsx`). Lưu ý: file lớn (hàng nghìn dòng + hàng chục nghìn defined name rác) mất vài phút để dựng/tính lại. Thư mục `mep_pricing/` trong phiên chỉ là bản làm việc tạm; không chép nó vào thư mục dự án/thư mục chia sẻ NCC.

### Bước 1 – Quét file
```
python mep_pricing/inventory.py "<file CĐT>.xlsx" cfg.json
```
Kết quả: mỗi sheet được xếp loại **MEP** (kèm mã hệ E/ELV/P/F/MVAC/EQ), **TONG_HOP**, **KHONG_MEP**, **LAN_MEP** (sheet không MEP nhưng có mục MEP bên trong, kèm lý do), **KHAC** (sheet có ĐVT nhưng không nhận ra hệ – VD XLNT, Hồ bơi); kiểm tra bố cục cột có đồng nhất không (sheet khác bố cục, VD Bill "Công tác chuẩn bị" chỉ có Đơn giá/Thành tiền, KHÔNG dựng được khung – giữ nguyên và báo). Đọc kỹ, tự sửa những chỗ phân loại sai rõ ràng trước khi hỏi.

### Bước 2 – Hỏi người dùng (AskUserQuestion, tối đa 4 câu/lượt, có thể 2 lượt)
Lượt 1:
1. **Thông tin dự án**: tên dự án hiển thị trên INDEX; nhãn lần nộp (R1/R2…, ngày); nhãn lần nộp trước.
2. **Hệ số**: dùng mặc định (W Rate 1,17 · W-PRELIM 1,03 · NTP 1,12 · WEC 1,02 · PRE 1,05 · HO 2,5%) hay nhập khác. Người dùng nói "để nguyên như setup ban đầu" = mặc định này.
3. **Xác nhận danh sách sheet MEP + mã hệ** (trình bảng ngắn; sheet PCCC thường gồm cả báo cháy, hút khói, chống sét → mã F; sheet "Phần thiết bị" → EQ; sheet KHAC như XLNT/Hồ bơi: thêm vào MEP với `force_code` hay bỏ).
4. **Sheet lẫn MEP** (LAN_MEP): giữ nguyên / xử lý như sheet MEP / xóa. **Cảnh báo trước khi người dùng chọn "xử lý như MEP"**: các sheet kiến trúc/cảnh quan không tự gán mã đúng được (thử nghiệm gán cây xanh → mã van, cửa ngăn cháy → ống gió) nên dùng `no_autocode_sheets` (để mã trống, người làm giá tự gán) và các dòng chưa mã làm `#N/A` lan lên INDEX/BANG TONG HOP cho tới khi gán xong – nói rõ hậu quả này.

Lượt 2:
5. **XÓA sheet không thuộc MEP** – liệt kê theo nhóm (Kết cấu, Kiến trúc-hoàn thiện, Bill chung, Cảnh quan-giao thông, Phí QL…), multiSelect, luôn có lựa chọn "Chưa xóa, để tôi kiểm tra lại". Gợi ý sẵn (ghi "người dùng đã xóa ở dự án 2664"): KIẾN TRÚC VÀ HOÀN THIỆN (x.2), CÔNG TÁC ID, GIAO THÔNG. **Chỉ đưa vào `delete_sheets` những nhóm người dùng chọn rõ ràng.** Báo trước: dòng tổng hợp trỏ tới sheet bị xóa sẽ giữ tiêu đề, để trống số tiền (giống file MIS).
6. **Dọn defined name rác**: `broken` (khuyến nghị – xóa name #REF/link ngoài/sheet không tồn tại) · `all_junk` · `none`.
7. **Dự án này có cần sheet RATE không? (BẮT BUỘC HỎI, 1 câu riêng)** – Có (bảng giá dùng chung, nhập giá một lần) / Không. Chọn Có → `rate_sheet: true`, tạo sheet RATE. Chọn Không → `rate_sheet: false`: KHÔNG tạo sheet RATE, ô FROM RATE SHEET để trống cho người làm giá tự trỏ, mã gán thẳng vào Code1_Sys trên BILL. Chưa được trả lời thì không tự tạo RATE.
8. Tùy chọn: diện tích sàn (m²) để tính suất đầu tư MEP/m² (INDEX Q2 và khối tổng hợp); tên NCC cho cột SUPP1..7 theo hệ; vị trí INDEX/RATE (mặc định cuối workbook; RATE chỉ có khi đã chọn Có ở câu 7).

Nếu không có ai trả lời (chạy tự động): dùng mặc định, KHÔNG xóa sheet nào, KHÔNG tạo sheet RATE (`rate_sheet: false`, vì chỉ tạo khi người dùng chọn Có), ghi rõ giả định.

### Bước 3 – Dựng file
Hoàn thiện `cfg.json` (mẫu ở mục 4) rồi chạy:
```
python mep_pricing/build_pricing.py cfg.json
```
Script: dọn name → cập nhật toàn bộ công thức (kể cả tham chiếu từ sheet tổng hợp) → xóa sheet đã xác nhận → chèn cột KL WEC & Thành tiền WEC trên từng sheet MEP (giữ merge, độ rộng, vùng in, filter, CF) → điền công thức + vùng làm việc (từ cột N) → gán mã tự động (vào sheet RATE khi `rate_sheet: true`) → khóa freeze A10 → tạo sheet RATE → tạo INDEX → thêm cột WEC vào sheet tổng hợp → đặt INDEX, RATE ở cuối → ghi `<output>_log.json`.

### Bước 4 – Kiểm tra (bắt buộc trước khi bàn giao)
1. Tính lại bằng LibreOffice; **không được phát sinh lỗi mới** (#REF!, #NAME?, #DIV/0!…). Lỗi có sẵn trong file CĐT thì báo riêng, không tự sửa. `#N/A` chỉ được phép ở dòng chưa gán mã (có chủ đích) – liệt kê số dòng và hậu quả (lan lên tổng).
2. Thử nhanh trên **bản sao** (đã bỏ các sheet còn dòng chưa mã): điền giá giả vào RATE!J:K (chế độ RATE) hoặc SUPP1 & SUBC1 LABOR (chế độ cũ) + KL WEC → INDEX dòng "Chênh lệch (Tổng theo mã − Tổng Bill)" = 0, tổng cột WEC ở sheet tổng hợp = tổng các Bill MEP. Xóa bản sao sau khi thử.
3. **Thử liên kết RATE** (bản sao): đổi giá 1 dòng RATE có "Số dòng" lớn → đúng ngần ấy dòng BILL đổi theo; gõ trùng CODE 2 cho 2 dòng RATE → cả hai dòng lấy cùng giá; không phát sinh `#N/A` / `#VALUE!` (kể cả mô tả > 255 ký tự, có `* ? ~`, có xuống dòng).
4. Xem log: số dòng hạng mục, số dòng chưa gán mã (tô hồng), dòng có ĐVT mà thiếu KL, công thức đã bổ sung, mã mới chưa có trong thư viện, cảnh báo mã INDEX trùng, mô tả trùng khác mã/ĐVT trong RATE.
5. Soát mã: in bảng (hệ, mã → vài mô tả mẫu); sửa luật trong `autocode.py` nếu thấy gán sai hàng loạt rồi chạy lại. Mã tạm (VD `SUBP` cho bích chặn, tê thông hơi) phải liệt kê cho người dùng xác nhận.
6. **Kiểm tra vị trí cột WEC ở MỌI sheet tổng hợp** (mọi dòng trỏ tới sheet MEP phải có công thức WEC trỏ dòng TỔNG CỘNG, không trống; kiểm tra căn trang in vừa 1 trang ngang): đọc lại ô tiêu đề, cột THÀNH TIỀN WEC phải đứng liền sau THÀNH TIỀN và trước GHI CHÚ, chữ xanh dương, fill giống ô THÀNH TIỀN (lỗi từng gặp: cột WEC bị đặt sau GHI CHÚ, fill xanh lá khác màu).
7. **Đối chiếu sheet tổng hợp của CĐT**: so tổng cột WEC từng sheet tổng hợp với tổng các Bill; nếu lệch là do công thức CĐT trỏ sai cột (VD `='BILL 4.3'!$H$163` thay vì cột Thành tiền) → chỉ báo, không tự sửa.
8. Kiểm tra bố cục: vùng làm việc bắt đầu cột N, ô tiêu đề FROM RATE SHEET merge 2 ô và 2 cột giá dưới nó chữ xanh dương, freeze A10 ở mọi BILL, INDEX/RATE ở cuối, không có `#REF!` mới.
9. Render 1 trang sheet MEP + INDEX + RATE ra ảnh để xem trình bày nếu có công cụ.

### Bước 5 – Bàn giao
**Khi chạy trong Add-in Excel:** add-in mở kết quả thành workbook MỚI chưa lưu (`Excel.createWorkbook`) hoặc tải file về; KHÔNG tự chọn nơi lưu – người dùng bấm Lưu và tự chọn thư mục. Khi chạy bằng script độc lập: lưu file kết quả vào một thư mục MỚI riêng (VD `03 - KHUNG GIA MEP R2 (NOI BO)` cạnh thư mục hồ sơ), không ghi vào thư mục dự án dùng chung với NCC.** Gửi kèm tóm tắt ngắn: số sheet MEP, số dòng, % đã gán mã, số dòng RATE, cảnh báo cần xử lý, sheet đã xóa/giữ/không dựng được, và hướng dẫn nhập giá (mục 5). Đề xuất bước tiếp: điền giá vật tư phổ thông từ thư viện giá (`mep-price-library`) vào RATE (cột NCC/giá chọn), rồi điền báo giá NCC riêng của dự án bằng skill `boq-price-match-fill-v50`/`v60`.

### Bước 6 – (Khi được yêu cầu) Điền KL CĐT cập nhật vào BOQ đã tách / BOQ làm giá
Áp dụng khi CĐT phát hành form mới có KL (VD form rev02 liên kết bảng tính). Quy tắc rút từ dự án 2664 (31.10.2026):
- KL của form là công thức liên kết sheet nội bộ (Điện nhẹ căn hộ, FF, TAHK, HVAC Hầm/Tháp…): đọc **giá trị cache** (`data_only`), không dùng công thức.
- Ghép dòng giữa các phiên bản BOQ bằng `difflib.SequenceMatcher` trên (mô tả chuẩn hóa, ĐVT), **chỉ nhận khớp chính xác**; không cấu trúc lại BOQ, không gán KL cho dòng không khớp – liệt kê riêng (HS1.0_CHUA KHOP, NTP_CHUA KHOP) để người dùng xử lý. Bill thay đổi mô tả/thêm dòng (VD PCCC báo cháy) sẽ không khớp hết.
- Gói NCC (sheet BILL xx + "Chi tiết nguồn" dùng SUMIFS): chỉ cập nhật cột K (KL) và L (NGUỒN) ở "Chi tiết nguồn" khi mô tả REV03 trùng mô tả Chi tiết; ghi nguồn dạng "KL CĐT rev02 (bảng tính 31.10) – {Bill} dòng {n}". Gói NTP giữ bill gốc: KL cột E, mô tả cột C, ĐVT cột D, dữ liệu từ dòng 10. KL WEC (cột F của khung làm giá) để trống.
- Sửa file xlsx bằng XML trực tiếp (zipfile + lxml) để không mất conditional-formatting mở rộng và ~6700 defined name; đặt `calcPr fullCalcOnLoad="1"`; kiểm tra lại bằng LibreOffice, không phát sinh lỗi mới.
- Kết quả lưu vào thư mục MỚI (VD `06 - CAP NHAT KL 31.10 (NOI BO)`) kèm báo cáo Excel (TOM TAT, DA DIEN, CHUA KHOP); file gốc giữ nguyên; thêm hậu tố "(KL cap nhat dd.mm)" vào tên file.
- Phần khối lượng điện khu công cộng (Congcong) liệt kê theo mạch, không ánh xạ tự động được sang dòng BOQ (cáp tách theo nhóm sử dụng và lõi đất Cu/PVC) – cần quy tắc nhóm hoặc bảng ánh xạ của người dùng, không tự gán.

## 3. Quy tắc bắt buộc
- Không xóa sheet, không xóa dòng khi chưa được xác nhận. Không sửa mô tả, ĐVT, KL của CĐT.
- KL WEC là Ô NHẬP TAY (để trống, chữ xanh) – người làm giá nhập khối lượng WEC đo bóc; KHÔNG đặt công thức = KL CĐT.
- Cột hệ số (Code3_SELECT): `=IF(mã="",NA(),VLOOKUP(mã,INDEX!$C$5:$M$400,10,0))` – KHÔNG bọc IFERROR; thiếu mã thì báo #N/A để buộc gán mã, không âm thầm lấy hệ số 1. **Phải có IF(mã="",NA(),…)** (chốt 15.12.2026): Excel VLOOKUP với ô mã TRỐNG khớp dòng trống trong INDEX và trả 0 → giá chọn = giá × 0 = 0 mà không báo lỗi. (Vùng tra luôn tuyệt đối và đủ rộng C:M; cột trả về là 10 = cột SELECT/L.)
- Công thức trên dòng hạng mục viết ĐƠN GIẢN, không IF / N(): **đơn giá Vật tư `=ROUND(N*$N$2,0)`, Nhân công `=ROUND(O*$N$2,0)`** (cột G, H của form chuẩn – làm tròn đơn vị, chốt 14.12.2026; N/O = UNIT RATE SELECTED, $N$2 = W Rate), Tổng `=G+H`, Thành tiền `=E*I`, Thành tiền WEC `=F*I`, FOR SUMIF `=F*G`, `=F*H` (thay cả công thức IF/ROUND có sẵn trong form CĐT). ROUND chỉ ở 2 cột đơn giá này; cột chọn giá P/Q (FROM RATE SHEET) vẫn CẤM ROUND theo skill điền-giá.
- **GIỮ NGUYÊN định dạng và MÀU NỀN (fill) tiêu đề của form CĐT** (chốt 15.12.2026 – bỏ quy tắc cũ tô xanh lá E2EFDA đè lên tiêu đề). 2 cột KL WEC và Thành tiền WEC lấy định dạng/nền của cột bên cạnh (KL, Thành tiền), chữ xanh dương (tiêu đề, hàng mã cột, dữ liệu, dòng subtotal).
- **Vùng in sát khung giá chính** (cột đầu form → cột GHI CHÚ; hàng theo vùng in CĐT, không có thì hàng 1 → dòng TỔNG CỘNG); vùng làm việc nằm NGOÀI vùng in. **Chế độ xem mặc định: Page Break Preview** (chốt 15.12.2026).
- Không bịa đơn giá. Đơn giá cũ có sẵn trong form (nếu có) bị thay bằng công thức và ghi vào log cảnh báo (BILL không còn cột "Lần nộp trước"). **Skill không tự điền hay tự chọn giá** (không MIN/ưu tiên NCC) – ô ĐƠN GIÁ CHỌN ở RATE (hoặc FROM RATE SHEET ở chế độ cũ) để trống.
- Màu chữ vùng làm việc: hệ số hàng 2 chữ đỏ đậm; tiêu đề FROM RATE SHEET chữ xanh dương đậm và MERGE 2 ô (cột MAT rate + cột LABOR rate) ở hàng tiêu đề trên, các tiêu đề khác chữ đen đậm, không tô nền.
- Ô nhập tay = chữ xanh (KL WEC, RATE F:H, RATE J:K); cột **Code1_Sys trên mọi sheet BILL luôn chữ XANH DƯƠNG** (kể cả khi là công thức INDEX ở chế độ RATE); ô công thức = chữ đen (NGOẠI LỆ: 2 cột giá FROM RATE SHEET – MAT rate và LABOR rate – luôn CHỮ XANH DƯƠNG ở mọi chế độ, kể cả khi là công thức INDEX từ RATE); cột mới trong vùng in lấy nền của cột bên cạnh (không tô màu riêng); vùng làm việc nằm ngoài vùng in.
- **QUY CÁCH ĐIỀN GIÁ THỐNG NHẤT** (giống hệt `boq-price-match-fill-v50` và `mep-price-library`):
  - **Giá** (SUPP1..7, SUBC1/SUBC2/SUBC3, MAT/LAB SEL, FOR SUMIF, các cột giá ở RATE và đơn giá VT/NC/Tổng/Thành tiền KL CĐT trên form): Arial, cỡ 10, **chữ đen**, **không in đậm**, **căn phải**; giữ định dạng số (`#,##0`). Ngoại lệ giữ nguyên: cột KL WEC & Thành tiền WEC chữ xanh dương; ô chọn giá RATE!J:K chữ xanh vì là ô người làm giá tự trỏ; 2 cột giá FROM RATE SHEET trên BILL (MAT rate, LABOR rate) cũng chữ xanh dương.
  - **Nhãn thương hiệu** (tên hãng ghi ở ô dòng tiêu đề nhóm, ngay trên dòng size/DN đầu tiên, cùng cột giá – do v50 hoặc thư viện giá điền vào cột SUPP): Arial, cỡ 10, **chữ xanh dương (0000FF)**, **in đậm**, **căn phải**. Chỉ ghi khi ô đó trống; ô đã có nhãn hãng khác thì hỏi trước. Nhãn chỉ nằm trong vùng làm việc, không ghi vào cột Ghi chú của vùng in.
- Vùng làm việc đặt CÙNG vị trí cột cho mọi sheet MEP (để copy/dán báo giá dễ), bắt đầu từ cột N.
- **CĂN TRANG IN (bắt buộc, làm tự động sau khi dựng khung)**: mọi sheet BILL MEP và mọi sheet tổng hợp được chèn cột WEC phải đặt Page Setup = **Fit to 1 page wide, chiều dọc tự do (fitToWidth=1, fitToHeight=0)**, bỏ scale cố định của form CĐT (VD 99), giữ hướng giấy; vùng in gồm cả 2 cột WEC. Không để cột Thành tiền WEC / Ghi chú bị tách sang trang in khác (Page Break Preview phải thấy cả form nằm trên 1 trang ngang). Vùng làm việc nằm ngoài vùng in.
- Kẻ ô VIỀN ĐEN (thin, màu đen) ở vùng làm việc CHỈ cho **2 hàng tiêu đề** và **các dòng hạng mục** (dòng có ĐVT – có KL, cần điền giá). Dòng chỉ có tên nhóm/mô tả, dòng trống, dòng tổng phụ: **KHÔNG kẻ** (chốt 15.12.2026 – bỏ quy tắc 18.11 "kẻ toàn bộ vùng", người dùng: kẻ hết không chuyên nghiệp). Ô hệ số hàng 1–2 (W Rate, Sub buy, WEC buy, Subc_prelim) cũng kẻ ô đầy đủ.
- **RATE**: mỗi (mô tả, hệ) một dòng, khóa tra cứu có `|HỆ`; luôn thoát `* ? ~` và cắt LEFT 200; F:H chữ xanh, I và X là công thức; J:K chữ xanh, định dạng `#,##0`; CF: F trống/không có trong INDEX = hồng, J:K cùng khóa với dòng trên = xám, có báo giá mà chưa chọn = hồng; freeze `C6`, filter hàng 5.
- INDEX: tô màu đầu mục – nhóm cấp 1 (A–G: CHI PHÍ CHUNG, HỆ THỐNG ĐIỆN, ĐIỆN NHẸ…) xanh lá, nhóm cấp 2 (I, II, III: TRUNG THẾ, THIẾT BỊ…) xám, dòng TỔNG CỘNG vàng; STT là công thức đếm theo mã; nhóm có SUBTOTAL bao đúng phạm vi con; số 0 hiện "-"; mã duy nhất.
- Mọi số tổng hợp là công thức sống (SUBTOTAL/SUMIF), không dán giá trị.
- Lưu file mới, không ghi đè file CĐT gốc, và không đặt vào thư mục dự án chia sẻ NCC.

## 4. Mẫu cfg.json
```json
{
 "input": "BOQ_CDT.xlsx", "output": "BOQ_CDT_LAMGIA_MEP_R1.xlsx",
 "project_name": "TÊN DỰ ÁN", "revision_label": "R1 (dd/mm/yyyy)", "prev_label": "LẦN NỘP TRƯỚC",
 "factors": {"W_RATE": 1.17, "W_PRELIM": 1.03, "NTP": 1.12, "WEC": 1.02, "PRE": 1.05},
 "head_office": 0.025, "gfa_m2": null, "autocode": true, "clean_names": "broken", "show_prev": false,
 "rate_sheet": true, "index_tracker": false, "index_position": "end",
 "suppliers": {"E": ["LS", "Schneider"], "MVAC": ["Daikin"]},
 "layout": {"header_row": 7, "first_data_row": 10,
            "cols": {"stt": "B", "desc": "C", "unit": "D", "qty": "E", "mat": "F", "lab": "G", "tot": "H", "amt": "I", "note": "J"}},
 "mep_sheets": {"BILL 4.3": "E", "BILL 4.4": "ELV", "BILL 4.5": "P", "BILL 4.6": "F", "BILL 4.7": "MVAC", "BILL 5.8": "EQ",
                "BILL 8.4": "P", "BILL 4.2": "MIX"},
 "force_code": {"BILL 8.4": "WTS"},
 "no_autocode_sheets": ["BILL 4.2"],
 "summary_sheets": ["BANG TONG HOP", "Bill 4-Ham"],
 "delete_sheets": []
}
```
`layout.cols` lấy từ kết quả inventory (cột theo form GỐC, trước khi chèn). Tên sheet phải đúng tuyệt đối (kể cả dấu cách cuối, VD `"BILL 5.3 "`). `rate_sheet: false` = chế độ cũ (không có RATE, ô FROM RATE SHEET để trống cho người làm giá tự trỏ). `index_position`: `"end"` (mặc định, INDEX rồi RATE ở cuối) hoặc `"front"`. `force_code` gán một mã cho mọi dòng của sheet (VD XLNT → `WTS`, Hồ bơi → `SWIMMING`; mã chưa có trong thư viện sẽ vào nhóm H – MÃ MỚI, nhớ báo hệ số cho người dùng). Hệ `MIX` (sheet lẫn MEP) luôn đi kèm `no_autocode_sheets`.

## 5. Hướng dẫn người làm giá (gửi kèm khi bàn giao)
1. Sheet INDEX, hàng 2: chỉnh hệ số nếu cần; cột BRAND/SELECT chỉnh hãng & kiểu mua theo mã. Nhập diện tích sàn ở Q2 để có đơn giá đồng/m².
2. **Sheet RATE (nhập giá một lần):** mỗi dòng là một mô tả duy nhất. Dán báo giá NCC vào NCC1–5 (L:P), thầu phụ vào NTP1–3 (Q:V), rồi ở **ĐƠN GIÁ CHỌN (J: vật tư, K: nhân công)** gõ số hoặc trỏ ô (VD `=L12`, `=R12`). Mọi dòng BILL cùng mô tả tự lấy giá (cột FROM RATE SHEET trên BILL là công thức, đừng gõ đè). Muốn hai mô tả khác nhau dùng chung giá: gõ cùng CODE 2 (và CODE 3) cho các dòng đó – giá lấy từ dòng đầu tiên của khóa. Sai mã vật tư: sửa CODE 1 tại RATE, mọi dòng cùng mô tả đổi theo. Ô J tô hồng = đã có báo giá chưa chọn; ô F tô hồng = chưa có mã.
3. Báo giá riêng theo dòng (khi một dòng cần giá khác): dán vào SUPP1..6 / SUBC1/SUBC2/SUBC3 trên BILL và trỏ thẳng ở RATE hoặc nhập đè có kiểm soát. Giá vật tư phổ thông có thể điền tự động từ thư viện giá bằng skill `mep-price-library`. Định dạng: giá chữ đen, Arial 10, không đậm, căn phải; nhãn hãng ở dòng tiêu đề nhóm chữ xanh dương, Arial 10, đậm, căn phải.
4. Nhập KL WEC (cột ngay sau KL CĐT, đang để trống) theo đo bóc của WEC. Chưa nhập thì Thành tiền WEC = 0.
5. Dòng BILL hiện `#N/A`: (a) chưa có mã – chọn mã ở RATE cột F; (b) mô tả không còn khớp RATE – thêm dòng vào cuối RATE (đủ B, W, F, G) và kéo công thức cột X, I.
6. Xem INDEX cuối bảng: Giá nộp, Giá gốc, % LN gộp/thuần, đối soát phải = 0, chênh lệch KL WEC so với KL CĐT.
7. Cột LẦN NỘP TRƯỚC (F:H) và CHÊNH LỆCH (N) trên INDEX luôn được tạo sẵn nhưng THU GỌN khi chưa có số liệu (bấm dấu + trên đầu cột để mở). Khi nộp lại / điều chỉnh giá: copy cột I:J (Vật tư, Nhân công) của lần nộp trước → Paste VALUES vào F:G; cột CHÊNH LỆCH tự hiện tăng/giảm theo từng mã (để trống khi chưa có giá cũ). Không cần biết đang là lần nộp thứ mấy. Muốn hiện sẵn các cột này: `"show_prev": true`.
8. Xóa sheet không dùng: nhờ skill xóa qua `delete_sheets` (không xóa tay trong Excel vì để lại `#REF!` ở INDEX/tổng hợp).

## 6. Lưu ý đã gặp
- File CĐT thường có hàng chục nghìn defined name rác (copy từ template cũ) → làm file nặng, chậm; nên dọn.
- Sheet PCCC có thể gồm báo cháy (mã FA), chữa cháy khí (AEROSOL/FM200/CO2S), hút khói/tăng áp (FANEI, DUCTEI, AIRG…), chống sét (EAR).
- Sheet cảnh quan có thể chứa chiếu sáng cảnh quan; Bill tạm tính có thể chứa đấu nối trung thế – hỏi người dùng.
- "cáp" và "cấp" giống nhau khi bỏ dấu – autocode đã tách riêng; khi thêm luật mới cần lưu ý.
- Cáp tiết diện lớn ghi dạng `Cu/XLPE/PVC/FR 3C-25mm2` (không có chữ "cáp"): ĐÃ SỬA (14.12.2026) – luật CABB nhận cả dạng `3C-25mm2`, `4Cx16`; vẫn soát lại các dòng cáp trong log mã.
- Luật gán mã chốt 14.12.2026: hố ga → `MH` (hệ số WEC); bệ máy hệ điện (`bệ máy/bệ đỡ`) → `ECIV`; ống luồn PVC vẫn TÁCH theo hệ (`ELVCONDPVC/PCONDPVC/MCONDPVC/FCONDPVC`).
- **Luật gán mã chốt 15.12.2026 theo khung làm giá chính thức MIS VER 01** (phép thử `check_autocode_ver01`):
  - Điện: cáp có 22/24kV → `MVCAB` (cáp DSTA hạ thế vẫn CABS/CABB); máy biến áp → `TRANS` (trước luật tủ trung thế); tủ MVSB/MVSG/RMU → `MVPANEL` (kể cả tên có "EVN"); trạm kiosk → `MVKIOS`; mương cáp trung thế → `MVCIV`; hố ga điện, móng trụ đèn, trụ bê tông, hố van → `xCIV` theo hệ; mối hàn hóa nhiệt → `EAR`; duct bank → `ESTK` (mọi hệ); tủ MCCP, bộ điều khiển chiếu sáng KNX → `DB`; trạm sạc → `EVC`; vật tư phụ ngay dưới nhóm trung thế → `MVSUB`; trong MỤC máy phát (tiêu đề mục chữ) vật tư phụ / chi phí khác → `GEN`; MỤC "YÊU CẦU LEED" → `LEED` (thêm vào thư viện mã, hệ số PRE) trừ trạm sạc/điện mặt trời; giấy phép đấu nối điện lực → `MVFEE`.
  - ELV: patch panel, switch, PDU, chuyển đổi quang, SFP, tủ cáp quang, ổ cắm RJ45/HDMI → `TEL` (không phải CABE dù có chữ UTP); cáp HDMI → `CABE`; switch ghi "CCTV" → `CCTV`; đầu dò nhiệt/ẩm/áp → `BMS`; POI, coupler, bộ chia N đường → `IBS`; UPS lấy mã theo hệ của mục.
  - Cấp thoát nước: bơm (kể cả dòng chỉ ghi "SP-11, Q=…, H=…" hoặc "kèm van, nối mềm và phụ kiện cần thiết") → `PPUMP`, không phải vật tư phụ; hệ thống hồ bơi → `SWIMMING`; chụp thông hơi → `FDRD`; MỤC tưới cỏ: mọi dòng trừ bơm, vật tư phụ → `IRRIGATION`; chi phí đấu nối hạ tầng cấp/thoát nước → `PFEE`.
  - Nhóm **"Bọc cách nhiệt / Ống bọc tiêu âm / Bọc bảo vệ chống UV / Công tác cách nhiệt"**: các dòng ống bên dưới là công tác bọc → ống nước `PINSU`, ống đồng `COPINSU`, ống nước ngưng `CONINSU`, ống gió `DUCTINSU`; nhóm khép ở dòng vật tư phụ, tiêu đề CHỮ IN kế tiếp hoặc mục chữ mới.
  - ĐHKK: FAL/EAL có lưới chắn côn trùng → `LOUVER` (không lưới → AIRG); dàn nóng ODU trong "CỤM AHU" → `AHU`, trong "CỤM PAU/FCU" → `FCU`, mô tả có "PAU" → `PAU`; bộ điều khiển/thermostat/gateway/bộ chia gas → `MEQUIP`; quạt SEAF/PAF → `FANEI`; dòng chỉ ghi độ dày tôn "0.58mm" → `DUCT` (dưới nhóm ống gió inox → `MINOX`); chi phí điền gas → `TCM`; hệ thống thoát nước ngưng → `CONP`.
  - PCCC: họng tiếp nước FDC, trụ cấp nước chữa cháy, tủ dụng cụ phá dỡ → `FEQUIP`; bình giãn nở → `FPUMP`; sơn lót chống ăn mòn → `FSTK`; cáp tín hiệu → `CABF`; điện thoại cứu hỏa → `FA`; ống HDPE → `HDPEP`; "hộp van" → van, "hố van" → `FCIV`.
  - Ngữ cảnh: tiêu đề nhóm dài vẫn dùng (chỉ lấy phần trước "bao gồm / including / kèm theo / ("); dòng ĐVT "lưu ý" là ghi chú CĐT, không dựng khung; sheet gộp nhiều hệ: tiêu đề "HỆ THỐNG… / HẠ TẦNG… / THIẾT BỊ VỆ SINH" có STT công thức cũng đổi hệ ("HỆ THỐNG ĐIỆN, ĐIỆN NHẸ" → Điện); mục thiết bị vệ sinh: vật tư phụ giữ SUBP (không ép SANT).
- **Mã người dùng chốt 15.12.2026 (ưu tiên CAO NHẤT – `autocode._user_rules`, chạy sau mọi luật khác):** công tắc (chữ "công tắc", không phải "công tác"; switch 1 way/gang) → `SSSO` (trừ công tắc áp suất/dòng chảy/mực nước/phao/cách ly, hộp chứa công tắc, switch mạng = TEL); mọi cáp trong hệ ELV → `CABE` (trừ thang/máng/ống/tủ/quản lý cáp); bơm cấp thoát nước → `PPUMP` (bơm nước thải/thoát nước dù nằm dưới tiêu đề chữa cháy); bơm PCCC (sheet PCCC, hoặc mô tả/ngữ cảnh chữa cháy, jockey) → `FPUMP`; bơm hệ ĐHKK → `CHPUMP`; quạt thông gió → `FAN`; quạt tạo áp / hút khói (SEAF, SEF, PAF, SPF, "fire rated", "300°C") → `FANEI` (đổi tên từ SMFAN); van ở sheet PCCC hoặc dưới mục "CẤP NƯỚC CHỮA CHÁY" → `FVAL` (trừ hệ chữa cháy khí); van PICV → `PICVVAL` (mã mới, hệ MVAC, PRE*NTP). Bơm trong mục máy phát (bơm dầu) giữ `GEN`; tủ MCCP quạt giữ `DB`.
  **Sửa 15.12.2026 (v1.0.29, lỗi thấy ở khung nộp dự án thứ hai):** các luật thiết bị chỉ áp cho dòng **BẮT ĐẦU** bằng thiết bị đó – trước đây tìm chữ ở BẤT KỲ đâu trong mô tả nên "Van cổng kèm công tắc giám sát" thành SSSO, "Vật tư phụ lắp đặt công tắc, ổ cắm" thành SSSO, "Tủ rack … 6 lỗ cắm" / "Đầu ghi hình … ổ cắm" thành SSSO, "Đầu ghi … cáp mạng" thành CABE, "Module điều khiển quạt / giám sát bơm" thành FAN/FANEI/FPUMP (đúng là `FA`). Nay: công tắc/dimmer/chiết áp đầu dòng → `SSSO`; ổ cắm trong hệ ELV đầu dòng → `SSSO`; cáp ELV khi dòng bắt đầu bằng cáp/dây hoặc quy cách cáp → `CABE` (hộp nối + domino, switch, tủ rack không phải cáp); module/giám sát không phải quạt/bơm. Thêm: mục "HỆ THỐNG XỬ LÝ NƯỚC THẢI" → `WTS` (cả chi phí quan trắc); dòng trọn gói "… hệ thống hồ bơi" → `SWIMMING`; "thỏa thuận đấu nối điện" → `MVFEE`.
  - (15.12.2026, v1.0.30) Cảnh quan: "Lỗ thoát nước hông" → `FDRD`, "Hệ thống tưới" → `IRRIGATION` (trước đây không có mã → #N/A). Trong sheet gộp / PART, tiêu đề mục "Phần thiết bị" TRƠN (thiết bị sân chơi, bồn cây…) KHÔNG phải hệ MEP – không dựng khung; sheet tên "Phần thiết bị" vẫn là EQ.
  - (15.12.2026, v1.0.31 – dự án thứ ba, file xuất từ Google Sheets) **Form Đơn giá VT|NC|HAO HỤT|TỔNG + Thành tiền VT|NC|HAO HỤT|TỔNG**: hàng tiêu đề phụ chỉ lấy VT/NC/Tổng ĐƠN GIÁ bên trái cột Thành tiền; cột "Tổng" của nhóm Thành tiền là cột thành tiền chính (cột THÀNH TIỀN WEC chèn sau nó); "Hao hụt / Wastage" của nhóm đơn giá cộng vào Tổng như Vận chuyển. Trước đây chữ lặp lại ghi đè → lấy cột thành tiền làm đơn giá → tham chiếu vòng, hàng nghìn ô #VALUE!.
  - **Làm sạch trước khi lưu (`excel_safe`)**: hàm Excel đời mới thiếu tiền tố (`CONCAT(` của Google Sheets) → `_xlfn.CONCAT(`; bỏ quy tắc định dạng có điều kiện có công thức `#REF!`. Thiếu bước này add-in ghi vào file đang mở báo "internal error" và ô ra #NAME?.
  - Add-in ghi vào file đang mở: nếu chèn cả file một lần thất bại → tự chèn lại TỪNG sheet; vẫn lỗi thì báo đúng tên sheet Excel không nhận (thay cho "internal error").  - (15.12.2026, v1.0.34) **Chữ có dấu tách rời** (file Google Sheets/Mac: "u" + dấu hỏi riêng): `autocode.norm` chuẩn hóa NFC trước khi dò – trước đây "tủ/cấp" không nhận ra, tủ điện ra GEN/EAR theo tiêu đề cũ. **`_xludf.CONCAT(`** (Excel coi là hàm người dùng, #NAME?) → `_xlfn.CONCAT(`. KHÔNG đổi quy ước mã: ~20 luật sửa theo khung đã nộp ở v1.0.33 đã HOÀN LẠI – người dùng chốt: mã trong add-in là mới nhất, khung nộp cũ không làm chuẩn; mọi đổi luật mã phải được người dùng duyệt trước.
  - (15.12.2026, v1.0.35 – NGƯỜI DÙNG DUYỆT 17 mục, đối chiếu khung alias TGI) Đầu dò nhiệt/khói = FA ("dầu DO" vẫn GEN); cáp ghi quy cách "3C-70mm2…24KV" / "Cáp trung thế…" = MVCAB (trước luật tủ MVSG); "Đào và tái lắp/lấp đất" = DD theo hệ; phụ kiện trong nhóm BUSWAY (3 tiêu đề gần nhất) = BUSWAY, trừ tủ/MCCB/tiếp địa/cáp; tủ điện tên quạt "SEAF.B.2" ở hệ Điện = DB; "Thanh/dây nối đất…" = EAR; **ống luồn GI/thép/IMC/EMT = CONDGI** (mã mới trong thư viện, hệ E, PRE*NTP; hệ khác vẫn PSTK/FSTK); "Wifi…/Access point" = TEL; ống ghen / "luồn dây" = CONDPVC theo hệ; "Bệ quán tính" = PCIV; "Bồn nước/inox/… m3" = TANK; "Thử áp/thử kín…" = TC theo hệ (TCP/TCM/TCF); MVAC: "Ø… kèm cách nhiệt" = COPP, "…nước ngưng kèm cách nhiệt" = CONP, "Nối mềm…" = FDUCT, chỉ kích thước dưới nhóm van chặn lửa/MFD = MFD, ống gió dưới nhóm "chống cháy / EIxx" = DUCTEI.
  - (15.12.2026, v1.0.37 – người dùng chốt) **ESTK (E + STK = ống thép tráng kẽm hệ điện) GỘP vào CONDGI**: ống luồn GI/thép/IMC/EMT và "duct bank" đều = CONDGI ("Ống luồn GI / thép tráng kẽm"); ESTK không còn trong thư viện, mã ESTK cũ tự đổi thành CONDGI. Hệ khác vẫn PSTK/FSTK.
  - (15.12.2026, v1.0.38 – alias TLDA) Tiêu đề phụ **"NC + MTC"** (nhân công + máy thi công) = cột NHÂN CÔNG. Trước đây không nhận -> sheet thiếu cột nhân công -> "Chưa có sheet MEP nào để dựng khung".
  - (15.12.2026, v1.0.39) **Đọc bố cục như người làm giá**: (1) chữ tiêu đề không rõ -> `inventory.infer_by_structure` suy theo CÔNG THỨC dòng hạng mục (cột cộng các ô cùng hàng = Tổng, số hạng = VT, NC, [phụ]; cột KL × Tổng = Thành tiền), form trống công thức thì theo VỊ TRÍ (3–4 cột có tiêu đề giữa KL và nhóm Thành tiền = VT, NC, [phụ], Tổng); chỉ điền cột còn thiếu (`guessed`). (2) Mở rộng chữ nhận diện cột con: Lắp đặt / Thi công / Installation / Workmanship / NC / MTC; VT / Vật liệu / Supply; Cộng / Sum / Đơn giá tổng hợp; chỉ xét cột BÊN PHẢI cột KL. (3) Quét trả `missing` (cột còn thiếu) – add-in báo đúng tên cột thiếu, sheet MEP thiếu cột nằm ở nhóm "Cần chọn cột", người dùng gõ chữ cái cột (roles[sheet].cols ghi đè bố cục); không còn chỉ báo "Chưa có sheet MEP nào". (4) `precheck` rà trước: hàm Excel đời mới thiếu tiền tố, quy tắc tô màu #REF!, chữ dấu tách rời – báo "add-in tự xử lý".
  - (15.12.2026, v1.0.40) **Giữ dấu khi so luật mã** (`autocode.norm`): từ chỉ khác nhau ở dấu được giữ phân biệt – "công tắc" -> `cong taac` (công tác = công việc giữ `cong tac`), "dầu" -> `daau` (đầu dò/đầu nối/đấu giữ `dau`); dòng gõ KHÔNG dấu thì đoán theo ngữ cảnh (`GUESS_NO_ACCENT`); "công tác + dòng chảy/áp suất/phao/cửa/đèn/đơn/đôi…" (CĐT gõ sai dấu) vẫn là công tắc. Người dùng duyệt (alias TLDA): "Cầu thu" -> FDRD; **đế âm = phụ kiện công tắc, ổ cắm -> SSSO** (KHÔNG phải ống luồn). Sheet có số La Mã: "V"/"I"/"X" đứng một mình là mục con (không phải mục lớn chữ cái) -> "V. Công tác khác" được dựng khung; mục lớn chữ cái mang luôn ĐVT/KL ("F. Chi phí thiết kế – Gói") vẫn là ranh giới phần.
  - (15.12.2026, v1.0.41) **Hệ báo trộm = BURGLAR** (người dùng duyệt, alias PKU): dòng trong nhóm/mô tả "báo trộm / chống trộm / burglar / intrusion" là THIẾT BỊ -> BURGLAR (tủ trung tâm, đầu dò, còi, nút nhấn, công tắc cửa = cảm biến cửa…); cáp, ống luồn, thang máng, vật tư phụ, thử nghiệm trong nhóm giữ mã riêng.
  - (15.12.2026, v1.0.42) **Trình bày tiêu đề nhiều hàng** (alias TLDA, người dùng chụp lỗi): `header_bottom` tìm hàng cuối của khối tiêu đề gộp (VD "STT" gộp A3:A5) -> 2 cột WEC gộp đủ hàng (G3:G5, N3:N5) và freeze ngay DƯỚI tiêu đề (không cắt đôi "Vật tư / NC + MTC / Tổng"); ô tiêu đề nguồn nằm giữa ô gộp (VD "Tổng" cuối nhóm Thành tiền) -> lấy định dạng tiêu đề cột Khối lượng (đậm, nền, viền); dòng hạng mục NGOÀI phần MEP (F. Chi phí thiết kế…) vẫn chép nền/viền sang 2 cột WEC (không để ô trắng).
  - (15.12.2026, v1.0.43) **Vùng in khi form CĐT không đặt sẵn**: kéo từ hàng 1 tới dòng TỔNG CỘNG **và các dòng liền sau** (THUẾ VAT, THÀNH TIỀN SAU THUẾ, "Ghi chú: đơn giá đã bao gồm…") – trước đây dừng ở dòng tổng, các dòng này bị đẩy ra ngoài vùng in (alias TLDA, người dùng chụp lỗi; EHL thêm dòng ghi chú). Form có vùng in sẵn: giữ hàng của CĐT như cũ.
  - (15.12.2026, v1.0.44) **INDEX / Summary chỉ TRỎ vào ô tổng có sẵn của form** (người dùng chốt – không tự tạo ô khi không cần), sheet PART chọn theo thứ tự: (1) form có dòng tổng riêng phần MEP ("Cộng phần MEP", "Tổng phần D…": SUBTOTAL/SUM cột Thành tiền cộng từ đầu mục MEP) -> trỏ Thành tiền / Thành tiền WEC dòng đó; (2) form có chèn cột WEC + dòng TỔNG CỘNG -> trỏ ô dòng TỔNG CỘNG (cột WEC chỉ có công thức ở dòng MEP nên = tổng phần MEP); (3) chỉ khi form KHÔNG chèn cột (MEP và xây dựng chung 1 cột Thành tiền) và không có dòng tổng phần MEP mới tạo ô "TỔNG PHẦN MEP" ở vùng làm việc. Ô tổng Thành tiền CĐT bỏ trống -> điền SUBTOTAL để đối soát (alias TLDA, MIS).
  - (15.12.2026, v1.0.45) Người dùng chốt: bỏ hẳn ô "TỔNG PHẦN MEP" – kể cả form KHÔNG chèn cột (alias PKU) cũng trỏ dòng TỔNG CỘNG. Đã đối chiếu 4 khung mẫu (MIS VER 01, EHL phần thân, THE GIO HS 1.0, BNM): Summary/INDEX đều trỏ ô Thành tiền + Thành tiền WEC của dòng TỔNG CỘNG (hoặc dòng tổng của sheet tổng hợp có sẵn), sheet lẫn xây dựng (MIS B8-In Civil) cũng vậy. Chỉ sheet không có dòng tổng nào mới cần ô tổng dưới bảng.
  - Chỗ VER 01 tự mâu thuẫn, add-in theo đa số/luật cũ: hố ga thoát nước `MH` (VER 01 có chỗ PCIV); ống luồn ELV `ELVCONDPVC/ELVCONDHDPE`; ống gió SUS `MINOX`; cáp nguồn ELV `CABE`; quạt SEAF/PAF luôn FANEI.
- Sheet có bố cục cột khác nhau: `inventory.py` ghi bố cục RIÊNG từng sheet vào `layout.sheet_cols / sheet_first / sheet_header`; build_pricing dựng mỗi sheet theo đúng cột của chính nó (vùng làm việc vẫn cùng một vị trí cho mọi sheet). Sheet thiếu cột Vật tư/Nhân công/Tổng thì bị bỏ qua và báo.
- Hàm mới (MINIFS, XLOOKUP…) phải ghi tiền tố `_xlfn.` khi ghi bằng openpyxl, nếu không Excel báo #NAME?.
- Sheet CĐT lẫn MEP/không MEP không có khớp mã đáng tin: tắt tự gán mã, để người làm giá gán tay.
- Sheet tổng hợp của CĐT có thể trỏ sai cột/sai dòng (H "Tổng đơn giá" thay vì I "Thành tiền", hoặc dòng cũ sau khi CĐT chèn dòng): cột WEC luôn trỏ đúng dòng TỔNG CỘNG của sheet MEP, ô CĐT giữ nguyên và chỉ báo cảnh báo trong log; INDEX là số tin cậy. Báo người dùng, không tự sửa ô CĐT.
- Sau khi gán mã chỉ còn một vài dòng chưa mã ở sheet MEP thật (VD bích chặn, tê thông hơi): có thể gán mã tạm `SUBP` nhưng phải liệt kê để xác nhận.
- Ô dấu "…" ở hàng số cột (K9/L9) trong form CĐT không được tính là dữ liệu khi xác định vị trí vùng làm việc.

## Phụ lục – mã nguồn đi kèm
- `scripts/autocode.py`, `scripts/codelib.py`, `scripts/inventory.py`, `scripts/build_pricing.py` (bản 14.12.2026 – hợp nhất: SUBC3, merge cụm đôi, viền chỉ dòng hạng mục (15.12.2026), độ rộng đều theo tiêu đề (15.12.2026), ghi chú CĐT ngoài form giữ tại chỗ + log `cdt_notes` (15.12.2026), giữ hình ảnh/logo (Pillow), cột WEC tổng hợp luôn trỏ dòng TỔNG CỘNG, bố cục riêng từng sheet; `build_pricing.main()` nhận cfg dạng dict và trả báo cáo; `inventory.scan()` trả JSON cho add-in).
- Kiểm thử: `tests/` ở gốc repo (`npm test`) dựng khung trên BOQ giả lập, tính lại bằng LibreOffice, đối soát INDEX = 0, kiểm chọn giá.
- Chỉ cần thư viện `openpyxl` (và LibreOffice nếu muốn tính lại để kiểm tra). Không cần skill kho mã nào khác.
- Muốn sửa luật/mã: sửa trực tiếp trong `scripts/` của skill này.
