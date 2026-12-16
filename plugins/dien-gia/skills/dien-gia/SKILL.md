---
name: "dien-gia"
description: "ĐIỀN GIÁ MEP trên BOQ đã dựng khung WEC/TPM: (1) điền giá NCC từ báo giá Excel/PDF vào cột SUPP – khớp theo kích thước/mã/từ khóa, nhãn HÃNG-dd.mm, giá dạng công thức, đối chiếu tổng, phụ phí; (2) \"chọn giá\" vào FROM RATE SHEET bằng tham chiếu thẳng (không MAX/ROUND); (3) hàng vật tư phụ SUMPRODUCT; (4) xử lý sheet TPM_CHO_CLAUDE do add-in TPM Tender MEP chuyển sang; (5) nội suy giá khi được yêu cầu. Dùng chung mã chon_gia.py / dien_ncc.py với add-in Excel TPM Tender MEP."
---

## When to use
| Người dùng nói | Làm |
|---|---|
| "chọn giá" (sheet đang chọn / bill nêu tên / "tất cả") | Phần E + F, TỰ ĐỘNG, không hỏi lại |
| "điền giá NCC", gửi báo giá Excel/PDF, "báo giá cập nhật" | Phần A (+ F, G) |
| có sheet `TPM_CHO_CLAUDE` / dán câu lệnh "Chuyển cho Claude" của add-in | Phần A.8 |
| "điền nhân công", "rà soát lệch >25%" | làm theo mô tả người dùng, luôn áp dụng Phần F, G |
| "nội suy giá" (nói rõ) | Phần H – KHÔNG BAO GIỜ tự nội suy khi không được yêu cầu |
Phần F (vật tư phụ) và G (cấm MAX/ROUND/nội suy) áp dụng cho MỌI thao tác.

> **DÙNG CHUNG MÃ VỚI ADD-IN EXCEL "TPM Tender MEP"** (repo GitHub `phuon140100/tpm-tender-mep`). Quy tắc nằm trong `scripts/chon_gia.py` (Phần E, F, G) và `scripts/dien_ncc.py` (Phần A); add-in (tab "Điền giá") chạy CHÍNH hai file này. Khi sửa quy tắc: sửa script + mục tương ứng dưới đây, thêm phép thử `tests/checks.py`, `cd tests && npm test` (0 lỗi), đẩy lên GitHub, đóng gói lại skill (`tools/dong-goi-skill.ps1`). Không sửa quy tắc chỉ bằng lời trong SKILL.md.

## Chạy ở đâu – 3 cách, CÙNG một bộ quy tắc
1. **Add-in TPM Tender MEP** (tab Điền giá): chạy script, người dùng tick duyệt ô "cần xem", có Hoàn tác. Phần add-in không tự làm -> nút "Chuyển cho Claude" (Phần A.8).
2. **Claude chạy được Python với file** (claude.ai có công cụ chạy mã, Claude Code): dùng script trong `scripts/` (cần `openpyxl`; PDF cần `pdfplumber` hoặc `pypdf`):
   - Chọn giá: `python chon_gia.py "<file>.xlsx" [--sheet "BILL 4.5" …|--all]` -> xem kế hoạch; thêm `--apply --out "<file mới>.xlsx"` để ghi. `--overwrite` CHỈ khi người dùng đã đồng ý ghi đè các ô `conflicts` (liệt kê ô, hỏi trước).
   - Điền giá NCC: `python dien_ncc.py "<BOQ khung>.xlsx" "<báo giá>.xlsx|.pdf" --ncc "Tên NCC" --date dd.mm [--brand HÃNG] [--discount 2] [--suffix "(VE)"] [--update] [--fee prelim]` -> in kế hoạch JSON (`check` đối chiếu tổng, `fees` phụ phí, `sheets[].writes` ô giá kèm `sure`, `labels`, `unused` hạng mục báo giá chưa khớp). Trình bày cho người dùng: số ô chắc chắn / cần xem theo sheet, danh sách ô cần xem (Ô – mô tả BOQ – dòng báo giá – giá – lý do), phụ phí (HỎI), hạng mục chưa khớp. Ghi: thêm `--apply --out "<file mới>.xlsx"` (mặc định chỉ ô chắc chắn; ô cần xem người dùng đã duyệt: `--include "BILL 4.5!X12,BILL 4.5!X14"` hoặc `--include all`).
   - File vừa tạo bằng openpyxl chưa có giá trị đã tính: tính lại bằng LibreOffice trước (`soffice --headless --convert-to xlsx --outdir tinh_lai "<file>.xlsx"`) rồi đọc file trong `tinh_lai/`.
3. **Claude for Excel / không chạy được Python với file**: thao tác TRỰC TIẾP trên sổ đang mở, làm đúng các quy tắc chữ dưới đây (chúng là bản mô tả đầy đủ của script). Trình tự bắt buộc:
   a. Đọc tiêu đề (hàng có "FROM RATE SHEET", "UNIT RATE SELECTED", "SUPP1…", "SUBC1", ĐVT, mô tả, "KHỐI LƯỢNG WEC") để xác định cột – không giả định chữ cái cột.
   b. Đọc báo giá (Phần A.1), đối chiếu tổng TRƯỚC khi ghi.
   c. Lập bảng đề xuất (Ô – mô tả BOQ – dòng báo giá – giá – mức chắc chắn/cần xem – lý do), HỎI phụ phí, chờ người dùng duyệt các ô "cần xem".
   d. Ghi theo A.5 (giá công thức, nhãn, định dạng). Không ghi ô nào ngoài danh sách đã báo.
   e. Đọc lại ô vừa ghi (giá + nhãn, không #REF!/#NAME?) rồi mới báo xong (A.7).
   Khối lượng lớn: ưu tiên dùng add-in cho phần chính (không tốn token), Claude xử lý phần còn lại qua `TPM_CHO_CLAUDE`.

## Phần A – Điền giá NCC từ báo giá Excel/PDF vào SUPP (`scripts/dien_ncc.py`, chốt 16.12.2026)
Chuẩn vận hành = skill điền giá ở tài khoản Claude kia của người dùng (dien_gia_core / dien_gia_excel): nhãn, công thức giá, phụ phí, báo giá cập nhật, đối chiếu tổng, đọc PDF lấy theo skill đó; bộ khớp giữ của add-in (so trên BOQ thật: ít ô "chắc chắn" sai hơn, một dòng báo giá điền được nhiều dòng BOQ). **Điền giá NCC KHÔNG ghi cột FROM RATE SHEET (MAT/LABOR rate) – việc đó là Phần E khi người dùng nói "chọn giá".**
1. **Đọc báo giá:** mọi sheet; tự tìm hàng tiêu đề có cột Mô tả + Đơn giá (bỏ Thành tiền; đơn giá tách Vật tư/Nhân công thì lấy Vật tư), thêm ĐVT, SL, Thành tiền, Hãng, Quy cách/Model nếu có. Dòng có mô tả mà không có giá = tiêu đề nhóm của báo giá (trừ dòng Tổng cộng/Cộng/Total – lấy số để đối chiếu); dòng chỉ ghi quy cách (DN50…) ghép với tiêu đề đó.
   - **PDF có chữ:** cuối mỗi dòng tìm bộ SL – đơn giá – thành tiền sao cho SL × đơn giá = thành tiền (vá lỗi PDF tách chữ số đầu `1 26.500.000` -> 126.500.000, KHÔNG bỏ chữ số lẻ; đọc `1,00`, `1.500,5`; bỏ số kiểu `VAT 10%`); bỏ STT, tách ĐVT cuối phần chữ.
   - **PDF scan** (không có chữ): script/add-in báo lại, không đoán. Claude (chat) xem ảnh trang để đọc từng dòng, ghi rõ "đọc từ ảnh", vẫn phải qua đối chiếu tổng; số nào không đọc chắc -> hỏi, không đoán.
   - **Đối chiếu (bắt buộc):** SL × đơn giá = thành tiền từng dòng; tổng các dòng = tổng báo giá (dòng Tổng cộng, trước VAT). Lệch -> add-in đưa mọi ô về "cần xem" + cảnh báo; Claude (chat) DỪNG, đọc lại báo giá, báo dòng lệch – không tự đoán số. Không có SL/tổng -> báo "chưa đối chiếu".
   - **Phụ phí / hạng mục không có trong BOQ** (vận chuyển, bốc xếp, giao hàng, đóng gói, phí lắp đặt chung…): không khớp vào BOQ; HỎI TRƯỚC, câu hỏi đặt ở ĐẦU báo cáo: (1) cộng thẳng vào giá từng hạng mục, hay (2) nhân % PRELIM. Chưa trả lời -> ghi giá gốc.
     - (2) PRELIM: hệ số = round(1 + tổng phụ phí / tổng thành tiền các hạng mục đã khớp, 2) (không gồm dòng bổ sung và dòng "rate only"); ghi `=giá*1.05` – không dùng ROUND trong ô.
     - (1) Cộng thẳng: chỉ khi phí gắn với TỪNG hạng mục (báo giá ghi phí riêng cho dòng đó) hoặc người dùng nói rõ cách chia; ghi `=giá+phí` (VD `=180600+63600`). Phí chung không rõ cách chia -> hỏi. (Add-in chưa làm kiểu (1) -> Claude làm.)
2. **Phạm vi BOQ:** mọi sheet có nhóm FROM RATE SHEET (bỏ INDEX, RATE, TPM_CHO_CLAUDE, tổng hợp); dòng hạng mục (có ĐVT) trong thân bill, trước "CHI PHÍ KHÁC/CÁC CÔNG VIỆC KHÁC" và dòng TỔNG CỘNG cuối; bỏ dòng Vật tư phụ (Phần F). Dòng quy cách lấy tiêu đề cha làm ngữ cảnh.
3. **Khớp (không đoán):** kích thước cùng loại phải trùng (DN, D/Ø, AxB – đảo chiều được, mm², A/kW/l/s, độ dày); khác -> loại. Mọi con số trong dòng báo giá phải có ở BOQ; mã hiệu chữ+số (AHU-2F-01, MCCP-SP.1) phải trùng; từ khóa Việt/Anh quy về chung (pipe=ống, valve=van, check valve=van 1 chiều…); mã vật tư cột Code1_Sys so với mã gán cho dòng báo giá (trùng +, khác −). **Mã thiết bị** (WP-01, AHU-1/2: trùng +, khác -> cần xem), **lưu lượng/cột áp bơm** (Q m3/h, l/s ×3,6, H m: khác -> loại; trùng cả mã thiết bị lẫn Q/H -> chắc chắn dù tên gọi khác), **số lượng** (hai dòng báo giá ngang điểm khác giá: đúng một dòng có SL = KL BOQ -> chọn dòng đó).
   - **Chắc chắn** (ghi luôn / add-in tick sẵn): kích thước + số + mã hiệu trùng, ≥85% từ của dòng báo giá có ở BOQ, một dòng mô tả BOQ (Việt hoặc Anh) được báo giá bao ≥75%, mã không mâu thuẫn, không có hạng mục báo giá khác gần bằng điểm mà khác giá.
   - **Cần xem** (người dùng duyệt mới ghi): quy đổi D↔DN ống nhựa, chỉ một bên ghi kích thước, báo giá có từ BOQ không có (VD "Van cổng gang" ↔ "Van cổng"), BOQ ghi rõ hơn (Cu/XLPE/PVC ↔ Cu/PVC), số khác một phần, nhiều giá gần giống, báo giá lệch tổng.
   - **Gộp dòng** (Claude làm, add-in chưa làm): báo giá tách 2 dòng cho 1 dòng BOQ (VD công tắc + mặt) -> `=a+b`; một dòng BOQ "bao gồm" nhiều thành phần có giá riêng -> `=a+b+c`; báo giá gộp nhiều bộ cho nhiều dòng BOQ -> chia theo SL BOQ, ghi rõ `=2*14642000+4*6308000` khi một dòng BOQ gồm nhiều bộ. Luôn là "cần xem" – hỏi người dùng xác nhận.
   - Soát trên BOQ thật (giá SUPP team đã điền làm đáp án, 16.12.2026): ~3.600 ô, "chắc chắn" ~1.900 ô, sai giá ≈ 0.
4. **Cột đích theo TỪNG NHÓM DÒNG** (giữa 2 dòng tiêu đề): mỗi NCC giữ MỘT cột trong nhóm; NCC mới -> SUPP thấp nhất mà mọi dòng hạng mục của nhóm còn trống và ô tiêu đề nhóm trống (SUPP1 → SUPP2…; cột có giá ở nhóm khác không tính là bị chiếm). Hết cột -> báo, hỏi người dùng, không ghi đè. Ô đã có dữ liệu lúc ghi -> bỏ qua, báo lại. **Báo giá cập nhật** (người dùng nói / tick): dùng lại cột đã có nhãn của NCC/hãng đó trong nhóm, ghi đè giá + nhãn cũ; nhóm chưa có cột của NCC -> cột trống mới.
5. **Ghi:**
   - Giá dạng **công thức số gốc** `=25000` (PRELIM `=25000*1.05`, cộng thẳng `=25000+3000`), định dạng `#,##0`, Arial 10 đen, căn phải. Không ROUND/MAX/MIN/IF, không nội suy (Phần G).
   - **Nhãn `HÃNG-dd.mm`**: hãng người dùng nêu; trống -> hãng nhiều dòng nhất của báo giá; không có -> tên NCC. Hãng đó đã có nhãn của NCC khác trong nhóm -> `NCC/HÃNG-dd.mm`. Chiết khấu CHỈ khi người dùng nêu -> đuôi `(2%)`; hậu tố `(VE)`. Ghi ở **hàng không phải dòng hạng mục, ngay trên dòng giá** (dòng giá liền nhau dùng chung hàng trống/tiêu đề trên cả cụm; KHÔNG chèn hàng): Arial 10, xanh dương #0000FF, đậm, căn phải; KHÔNG đụng viền ô; không ghi đè nhãn cũ (trừ báo giá cập nhật của chính NCC đó).
   - Hãng của dòng báo giá khác hãng trên nhãn -> ghi chú (comment) ở ô giá "Hãng: …".
6. **Báo lại:** câu hỏi phụ phí ở đầu (nếu có); kết quả đối chiếu tổng; số ô chắc chắn / cần xem theo sheet; danh sách ô cần xem; **hạng mục báo giá chưa khớp dòng BOQ nào** (tên, quy cách, đơn giá, dòng trong báo giá) để điền tay. Sau đó, nếu người dùng muốn, chạy Phần E để cập nhật MAT rate.
7. **Xác minh trước khi báo xong:** đọc lại mọi ô giá + nhãn vừa ghi: đúng công thức, đúng cột, không #REF!/#NAME?, nhãn đúng hàng.
8. **Sheet `TPM_CHO_CLAUDE`** (add-in nút "Chuyển cho Claude", `dien_ncc.handoff`): bảng STT, Sheet, Ô đích, Việc cần làm, Mô tả BOQ, Gợi ý từ báo giá, Giá gợi ý, Lý do, Kết quả. Gồm: ô người dùng chưa tick (cần xem), dòng cùng nhóm với giá NCC này mà chưa khớp (Ô đích = cột SUPP của nhóm), hạng mục báo giá chưa dùng. Claude CHỈ đọc bảng này + báo giá đính kèm (không đọc lại cả file, ít token): từng dòng làm theo "Việc cần làm", ghi giá vào đúng "Ô đích" theo A.3–A.5 (dòng "Tìm dòng BOQ…" thì tìm dòng BOQ trong các sheet có khung, báo lại ô tìm được trước khi ghi), ghi kết quả từng dòng vào cột "Kết quả (Claude ghi)". Không sửa ô nào khác. Sheet này add-in xóa bằng nút "Dọn sheet" khi người dùng xác nhận.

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
- Khi "chọn giá" hoặc "điền giá": ô giá chỉ là (a) tham chiếu thẳng tới một ô cụ thể (`=T25`) hoặc (b) số gốc lấy từ báo giá, ghi dạng công thức `=25000`; được phép: nhân hệ số PRELIM `=25000*1.05`, cộng thành phần/phụ phí `=180600+63600`, nhiều bộ `=2*14642000+4*6308000` (Phần A). Giữ nguyên giá trị gốc, không làm tròn, không dùng IF.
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
