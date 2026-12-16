---
name: "dien-gia"
description: "ĐIỀN GIÁ PRO v2: \"chọn giá\" vào cột P/Q (FROM RATE SHEET) bằng tham chiếu thẳng tới ô giá được chọn (không MAX, không ROUND); hàng vật tư phụ theo công thức SUMPRODUCT. Dùng chung mã chon_gia.py với add-in Excel TPM Tender MEP."
---

## When to use
Người dùng gọi skill này rồi nói "chọn giá" / "điền giá" (cho sheet đang chọn hoặc bill được nêu): TỰ ĐỘNG làm Phần E, không hỏi lại.
Skill tự đủ để chạy độc lập: Phần E (chọn giá), F (vật tư phụ), G (đơn giản hóa công thức), H (nội suy) đều nằm trong file này. Với các thao tác khác (điền giá NCC vào SUPP, điền nhân công vào LABOR của SUBC, rà soát lệch >25%): làm theo mô tả của người dùng và vẫn áp dụng Phần F, G. Phần F áp dụng cho MỌI thao tác điền giá trên sheet có hàng vật tư phụ.

> **DÙNG CHUNG MÃ VỚI ADD-IN EXCEL "TPM Tender MEP"** (repo GitHub `phuon140100/tpm-tender-mep`). Quy tắc Phần E, F, G được lập trình trong `scripts/chon_gia.py`; add-in (tab "Điền giá") chạy CHÍNH file này. Khi sửa quy tắc: sửa `scripts/chon_gia.py` + mục tương ứng dưới đây, thêm phép thử vào `tests/checks.py`, chạy `cd tests && npm test` (0 lỗi) rồi đẩy lên GitHub. Không sửa quy tắc chỉ bằng lời trong SKILL.md.

## Cách chạy (Phần E + F + G)
1. Chuẩn bị: chép `scripts/chon_gia.py` (cùng thư mục với SKILL.md này) vào thư mục làm việc; cần `openpyxl`.
2. Nếu file chưa có giá trị đã tính (file vừa tạo bằng openpyxl), tính lại trước bằng LibreOffice: `soffice --headless --convert-to xlsx --outdir tinh_lai "<file>.xlsx"` và dùng file trong `tinh_lai/` để đọc giá trị (script tự đọc giá trị đã lưu trong file).
3. Xem kế hoạch (KHÔNG ghi): `python chon_gia.py "<file>.xlsx" --sheet "BILL 4.5"` (lặp `--sheet` cho nhiều sheet, hoặc `--all` = mọi sheet có nhóm FROM RATE SHEET; bỏ trống = sheet đang active).
   Kết quả JSON theo sheet: `writes` (ô sẽ ghi), `conflicts` (ô CẦN HỎI: đã có công thức/giá khác mẫu hoặc MAX/ROUND), `no_price` (dòng không có giá SUPP), `vtp` (dòng vật tư phụ + phạm vi), `chosen` (dòng → ô SUPP được chọn), `audit` (ô giá có MAX/MIN/ROUND), `cols` (cột đã nhận theo tiêu đề).
4. Ghi: `python chon_gia.py "<file>.xlsx" --sheet ... --apply --out "<file mới>.xlsx"`. Chỉ thêm `--overwrite` khi người dùng ĐÃ ĐỒNG Ý ghi đè các ô trong `conflicts` (hỏi trước, liệt kê ô).
5. Đọc lại xác minh (tính lại bằng LibreOffice): không có #REF!/#NAME?; P là tham chiếu ô đơn như `=T{n}`, không MAX/ROUND; dòng vật tư phụ đúng công thức + màu xanh.

## Phần A – Điền giá NCC từ báo giá Excel/PDF vào SUPP (16.12.2026, `scripts/dien_ncc.py` – KHÔNG dùng AI)
Chuẩn vận hành = skill điền giá ở tài khoản Claude kia (dien_gia_core / dien_gia_excel, chốt 16.12.2026): nhãn, công thức giá, phụ phí, báo giá cập nhật, đối chiếu tổng, đọc PDF lấy theo skill đó; bộ khớp giữ của add-in (đã so trên BOQ thật: ít ô "chắc" sai hơn, một dòng báo giá điền được nhiều dòng BOQ).
Add-in (tab Điền giá → "Điền giá NCC từ báo giá") và skill chạy chung mã: `python dien_ncc.py "<BOQ khung>.xlsx" "<báo giá>.xlsx" --ncc "Tên" [--date dd.mm]` (in kế hoạch JSON, không ghi).
1. Đọc báo giá: mọi sheet; tự tìm hàng tiêu đề có cột Mô tả + Đơn giá (bỏ Thành tiền; đơn giá tách Vật tư/Nhân công thì lấy Vật tư), thêm ĐVT, SL, Thành tiền, Hãng, Quy cách/Model nếu có. Dòng có mô tả mà không có giá = tiêu đề nhóm của báo giá (trừ dòng Tổng cộng/Cộng/Total – lấy số để đối chiếu); dòng chỉ ghi quy cách (DN50…) ghép với tiêu đề đó.
   - **PDF có chữ** (add-in tách dòng bằng pdf.js, `read_pdf_lines`): cuối mỗi dòng tìm bộ SL – đơn giá – thành tiền sao cho SL × đơn giá = thành tiền (vá lỗi PDF tách chữ số đầu `1 26.500.000`; đọc `1,00`, `1.500,5`; bỏ số kiểu `VAT 10%`); bỏ STT, tách ĐVT cuối phần chữ. **PDF scan** (không có chữ): báo lại, không đoán.
   - **Đối chiếu** (`reconcile`): SL × đơn giá = thành tiền từng dòng; tổng các dòng = một số ở dòng Tổng cộng. Lệch -> mọi ô về "cần xem" + cảnh báo đỏ; không có SL/tổng -> báo "chưa đối chiếu".
   - **Phụ phí** (vận chuyển, bốc xếp, giao hàng, đóng gói…): không khớp vào BOQ; HỎI trước (cảnh báo đầu kết quả). Chưa chọn -> giá gốc. Chọn PRELIM -> hệ số = round(1 + phụ phí / tổng thành tiền các hạng mục đã khớp, 2), ghi `=giá*hệ số`.
2. Quét mọi sheet có nhóm FROM RATE SHEET; dòng hạng mục (có ĐVT) trong thân bill; bỏ dòng Vật tư phụ (Phần F). Dòng quy cách lấy tiêu đề cha làm ngữ cảnh.
3. Khớp (không đoán): kích thước cùng loại phải trùng (DN, D/Ø, AxB – đảo chiều được, mm², A/kW/l/s, độ dày); khác -> loại. Mọi con số trong dòng báo giá phải có ở BOQ; mã hiệu chữ+số (AHU-2F-01, MCCP-SP.1) phải trùng; từ khóa Việt/Anh quy về chung (pipe=ống, valve=van, check valve=van 1 chiều…); mã vật tư cột Code1_Sys so với mã autocode gán cho dòng báo giá (trùng +, khác −). Thêm: **mã thiết bị** (WP-01, AHU-1/2: trùng +, khác -> cần xem), **lưu lượng/cột áp bơm** (Q m3/h, l/s ×3,6, H m: khác -> loại; trùng cả mã thiết bị lẫn Q/H -> chắc chắn dù tên gọi khác), **số lượng** (hai dòng báo giá ngang điểm khác giá: đúng một dòng có SL = KL BOQ -> chọn dòng đó).
   - **Chắc chắn** (tick sẵn): kích thước + số + mã hiệu trùng, ≥85% từ của dòng báo giá có ở BOQ, một dòng mô tả BOQ (Việt hoặc Anh) được báo giá bao ≥75%, mã không mâu thuẫn, không có hạng mục báo giá khác gần bằng điểm mà khác giá.
   - **Cần xem** (người dùng tick): quy đổi D↔DN ống nhựa, chỉ một bên ghi kích thước, báo giá có từ BOQ không có (VD "Van cổng gang" ↔ "Van cổng"), BOQ ghi rõ hơn (Cu/XLPE/PVC ↔ Cu/PVC), số khác một phần, nhiều giá gần giống.
   - Soát trên BOQ thật (giá SUPP đã điền của team làm đáp án, 16.12.2026): ~3.600 ô, "chắc chắn" ~1.900 ô, sai giá ≈ 0 (các lệch còn lại do file đáp án lệch dòng).
4. Cột đích theo TỪNG NHÓM DÒNG (giữa 2 dòng tiêu đề): SUPP thấp nhất mà mọi dòng hạng mục của nhóm còn trống và ô tiêu đề nhóm trống (SUPP1 → SUPP2…). Hết cột -> báo, không ghi đè. Ô đã có dữ liệu lúc ghi -> bỏ qua, báo lại. **Báo giá cập nhật** (người dùng tick): dùng lại cột đã có nhãn của NCC/hãng này trong nhóm, ghi đè giá + nhãn cũ; nhóm chưa có cột của NCC -> cột trống mới.
5. Ghi: giá dạng **công thức số gốc** `=25000` (PRELIM `=25000*1.05`), định dạng `#,##0`, không ROUND/MAX, không nội suy (Phần G), Arial 10 đen căn phải. Nhãn **`HÃNG-dd.mm`** (hãng người dùng nhập, trống -> hãng nhiều dòng nhất của báo giá, không có -> tên NCC; hãng đó đã có nhãn của NCC khác trong nhóm -> `NCC/HÃNG-dd.mm`; chiết khấu người dùng nêu -> đuôi `(2%)`; hậu tố `(VE)`) ở **hàng không phải dòng hạng mục, ngay trên dòng giá** (dòng giá liền nhau dùng chung hàng trống/tiêu đề trên cả cụm; không chèn hàng): Arial 10 xanh dương #0000FF đậm căn phải, không ghi đè nhãn cũ. Hãng khác hãng của nhãn -> ghi chú (comment) ở ô giá. Có nút Hoàn tác.
6. Báo lại: số ô chắc chắn / cần xem theo sheet, danh sách hạng mục báo giá chưa khớp (điền tay). Sau đó chạy Phần E để cập nhật MAT rate.
Chưa làm (để AI hỗ trợ sau, qua "Chuyển cho Claude"): cụm "bao gồm" cộng nhiều thành phần (`=a+b`), báo giá gộp nhiều bộ cho nhiều dòng BOQ, phụ phí "cộng thẳng vào từng dòng", nội suy cáp theo lõi (Phần A.4–A.5 của skill dien-gia-pro), OCR PDF scan.
7. (16.12.2026) **"Chuyển cho Claude"** (`dien_ncc.handoff`): phần add-in không tự làm được ghi vào sheet tạm `TPM_CHO_CLAUDE` (STT, Sheet, Ô đích, Việc cần làm, Mô tả BOQ, Gợi ý từ báo giá, Giá gợi ý, Lý do, Kết quả) gồm: ô người dùng không tick (cần xem/bỏ chọn), dòng cùng nhóm với giá NCC này mà chưa khớp (Ô đích = cột SUPP của nhóm; bỏ dòng vật tư phụ), hạng mục báo giá chưa dùng. Kèm câu lệnh dán vào **Claude for Excel** (`/dien-gia-pro … sheet TPM_CHO_CLAUDE …`, nêu tên NCC, ngày, file báo giá). Claude chỉ xử lý bảng này (ít token) và ghi kết quả vào cột cuối. Nút "Dọn sheet" xóa riêng sheet `TPM_CHO_CLAUDE` sau khi người dùng xác nhận. Khi Claude chạy skill này với sheet `TPM_CHO_CLAUDE`: chỉ ghi vào các "Ô đích" được liệt kê, theo Phần A, G.

## Phần E – "Chọn giá" vào nhóm FROM RATE SHEET (MAT rate, LABOR rate)
Cột được xác định bằng TIÊU ĐỀ (không giả định chữ cái cột): ô "FROM RATE SHEET" (MAT rate = cột đó, LABOR rate = cột kế), "UNIT RATE SELECTED" (MAT_SEL), SUPP1–7 = các cột sau FROM RATE SHEET tới trước "SUBC1", SUBC1 LABOR = cột thứ 2 của cụm SUBC1, "KHỐI LƯỢNG WEC", "ĐVT", mô tả. Với khung chuẩn hiện tại (khung-boq 14.12.2026): P/Q = FROM RATE SHEET, R:X = SUPP1–7, Z = SUBC1 LABOR, F = KL WEC, N = MAT_SEL. Nếu người dùng nói "tất cả" thì quét mọi sheet BILL x.y có nhóm FROM RATE SHEET.
Phạm vi dòng: mọi dòng hạng mục (có ĐVT) trong phần thân bill, trước các mục "CHI PHÍ KHÁC"/"CÁC CÔNG VIỆC KHÁC" và dòng TỔNG CỘNG cuối cùng (tổng phụ giữa bill không chặn). Bỏ qua dòng tiêu đề nhóm (không có ĐVT).
1. Dòng thường:
   - P = giá CAO NHẤT trong các cột SUPP cạnh bên, nhưng KHÔNG ghi công thức MAX. Đọc giá trị các ô SUPP, xác định ô có giá cao nhất rồi ghi công thức tham chiếu THẲNG tới chính ô đó, ví dụ `=T{n}`, để bấm vào ô P là thấy ngay đang lấy giá của ô nào. Nếu nhiều ô bằng giá cao nhất thì lấy ô đầu tiên từ trái sang. Nếu cả SUPP đều trống/không có giá số thì để trống P và liệt kê vào danh sách báo lại (giá dạng chữ không tính, có báo).
   - Q = nhân công SUBC1 cùng dòng: `=Z{n}` (cột SUBC1 LABOR).
   - P đang là tham chiếu tới một ô SUPP cùng dòng (lần chọn trước) thì được chọn lại theo giá mới.
2. Dòng "Vật tư phụ" / "Vật tư phụ kiện (ty treo, giá đỡ,...)": theo Phần F.
3. Định dạng: mọi ô P và Q đã ghi để chữ XANH DƯƠNG #0000FF (cả dòng thường và vật tư phụ), giữ number format hiện có.
4. Nếu P/Q đã có công thức người dùng tự đặt khác mẫu (kể cả công thức INDEX(RATE…) của chế độ có sheet RATE) hoặc số gõ tay thì báo lại và hỏi, không ghi đè. Không ghi cột khác.
5. Đọc lại xác minh: không có #REF!/#NAME?; kiểm tra mẫu vài dòng thường (P phải là tham chiếu ô đơn như `=T{n}`, tuyệt đối không có MAX/ROUND) và từng dòng vật tư phụ (công thức + màu). Lưu ý: dòng vật tư phụ có thể ra 0 khi KL WEC các hạng mục liên quan còn trống.
Done when: báo số dòng đã ghi, ô SUPP được chọn cho từng dòng (hoặc bảng tóm tắt dòng → ô), danh sách dòng vật tư phụ kèm phạm vi SUMPRODUCT, các dòng bỏ qua/không có giá, các ô cần hỏi.

## Phần G – Quy tắc đơn giản hóa công thức (áp dụng MỌI thao tác: chọn giá, điền giá NCC, điền nhân công, rà soát)
- Cấm ghi công thức `MAX`, `MIN`, `ROUND`, `ROUNDUP`, `ROUNDDOWN` hoặc bất kỳ hàm làm tròn nào vào ô giá.
- Cấm giá nội suy (ước lượng, nội suy giữa các mức công suất/kích thước, suy từ giá gần giống). Ô nào không có giá gốc thì để trống và báo lại, không tự suy ra. NGOẠI LỆ DUY NHẤT: khi người dùng nói rõ "nội suy giá" thì áp dụng Phần H.
- Khi "chọn giá" hoặc "điền giá": ô giá chỉ là (a) tham chiếu thẳng tới một ô cụ thể (`=T25`) hoặc (b) số gốc lấy từ báo giá. Giữ nguyên giá trị gốc, không làm tròn.
- Ngoại lệ duy nhất được giữ: công thức hàng Vật tư phụ ở Phần F (SUMPRODUCT, *5%, *25%) và `=<SUBC1 LABOR>{n}` cho cột Q, vì đây là quy tắc hệ số, không phải làm tròn/nội suy.
- Nếu ô đã có công thức MAX/ROUND/nội suy do lần chạy cũ: báo lại danh sách ô (`audit` của chon_gia.py) và hỏi trước khi thay bằng tham chiếu trực tiếp.

## Phần F – Hàng "Vật tư phụ" (áp dụng trong MỌI thao tác: điền giá NCC, điền nhân công, rà soát, chọn giá)
Khi chạy trên sheet có hàng vật tư phụ, hàng đó luôn theo quy tắc sau; không tự điền giá NCC/nhân công thủ công vào SUPP/SUBC cho hàng này (trừ khi người dùng yêu cầu riêng):
- P = `=SUMPRODUCT(F{a}:F{b},N{a}:N{b})*5%` — F = khối lượng WEC, N = đơn giá vật tư đã chọn; {a}:{b} = toàn bộ các dòng thuộc nhóm lớn (A.1.1, A.1.2, A.2, A.3, A.4...) nằm trước dòng vật tư phụ, không gồm chính dòng đó và không gồm dòng tiêu đề nhóm. Nhóm lớn có nhiều dòng vật tư phụ thì chia phạm vi nối tiếp, không tính trùng. Mẫu: P170 `=SUMPRODUCT(F138:F169,N138:N169)*5%`. (Nhóm lớn = dòng tiêu đề có STT dạng chữ: `A`, `A.1`, `A.1.1`, `I`, `II`…; sheet không có STT dạng chữ thì dùng STT số `1`, `1.1`.)
- Q = `=P{n}*25%`.
- Ô SUBC1 LABOR của hàng vật tư phụ là công thức của người dùng (vd `=10%*SUMPRODUCT(...)`): KHÔNG sửa, không ghi đè.
- P và Q chữ xanh dương #0000FF.
- Khi điền giá NCC hoặc nhân công: bỏ qua hàng vật tư phụ ở cột SUPP/SUBC, đồng thời đảm bảo P, Q của hàng đó đúng công thức trên (trống thì ghi, khác mẫu thì báo và hỏi).

## Phần H – Nội suy giá (CHỈ khi người dùng nói "nội suy giá") – chưa có trong add-in, làm bằng skill
Cơ sở dữ liệu: file `DU_LIEU_NOI_SUY_GIA.xlsx` trong thư mục THƯ VIỆN GIÁ\_DU_LIEU_NOI_SUY (đọc qua thiết bị; nếu không truy cập được thì yêu cầu người dùng đính kèm). Đọc sheet HUONG_DAN trước, rồi GIA_DU_AN (điểm giá gốc theo hệ: thang máy, XLNT, hồ bơi, FM-200 S-TEC, Firepro, Stat-X, LPG, phụ kiện báo cháy xả khí), NOI_SUY_MAU (đường giá + công thức), THIEU_DU_LIEU. Phần TL_* và TEXT_TRICH_XUAT_THU_VIEN.txt là giá niêm yết thư viện (loại D): chỉ làm hệ số/xu hướng, không thay giá chào thầu.
1. Chỉ dùng điểm gốc loại A (báo giá NCC có ngày); loại B (giá WEC đã điền) và C (BOQ NCC chưa rõ ngày) chỉ khi không có A và phải ghi rõ nguồn.
2. Hai điểm liền kề phải cùng NCC/hãng, cùng dòng sản phẩm, cùng điều kiện giá (chưa VAT, phạm vi VT/NC), cách nhau không quá ~90 ngày; điểm cần tìm nằm GIỮA hai điểm. Công thức tuyến tính: Giá = Giá_dưới + (Giá_trên − Giá_dưới) × (t − x_dưới)/(x_trên − x_dưới).
3. Không ngoại suy; không nội suy chéo cỡ bình FM-200; không nội suy theo số lượng; không trộn NCC (vd LPG). Ngoài dải hoặc thiếu điểm gốc thì để trống và báo lại theo THIEU_DU_LIEU.
4. Ô nội suy ghi SỐ (không ROUND), chữ màu cam, kèm ghi chú ô "NS: x1→y1 (ID P…), x2→y2 (ID P…), t=…". Không ghi đè ô đã có giá NCC thật. Cuối cùng liệt kê toàn bộ ô nội suy để người dùng duyệt trước khi dùng.
5. Cảnh báo kèm theo: báo giá hết hiệu lực (cột Tình trạng hiệu lực), xung đột VAT (vd Midea P0007), SL trong nguồn không nhất quán.
