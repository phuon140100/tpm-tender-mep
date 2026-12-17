# TIẾN ĐỘ – sổ bàn giao giữa các phiên / tài khoản Claude

> Chủ repo dùng **luân phiên 2 tài khoản Claude**. Mỗi phiên làm việc:
> 1. **Đầu phiên:** đọc `CLAUDE.md` (quy tắc) rồi file này (đang ở đâu), chạy `git pull`.
> 2. **Cuối phiên (hoặc khi người dùng báo sắp hết token):** cập nhật mục "Trạng thái" + "Việc dở" bên dưới, commit + push.
> Không ghi tên dự án/khách hàng, số liệu, đường dẫn cá nhân vào đây (repo có thể công khai) – chỉ ghi gọi tắt.

## Trạng thái (cập nhật 16.12.2026 – v1.0.71)
- Add-in chạy ổn trên 3 BOQ thật (gọi tắt **BNM** – 1 hệ/sheet, **PKU** – nhiều hệ/sheet, form song ngữ có cột KL nhà thầu,
  **MIS** – nhiều sheet MEP chung tiêu đề "Hệ thống cơ điện", hệ ở tên sheet; sheet hạ tầng có mục con phân cấp E/E.6/g).
- MIS v1.0.27 so với khung làm giá chính thức của người dùng (VER 01): khớp mã B8 319/322, Elec 695/695, ELV 222/224,
  PL 282/292, ACMV 667/671, FF-FA 230/230, Int MEP 178/195, Ext MEP 132/139 (v1.0.26: 2.395 dòng → v1.0.27: 2.728/2.875).
  Phần lệch còn lại là chỗ VER 01 tự mâu thuẫn (ghi ở SKILL.md mục "Luật gán mã chốt 15.12.2026").
- BNM/PKU dựng lại bằng v1.0.27: 0 lỗi công thức; mã đổi so với v1.0.26 đều theo hướng VER 01 (cáp 24kV → MVCAB, hố ga/móng → ECIV,
  bơm → PPUMP, cáp tín hiệu PCCC → CABF, đầu dò BMS, thermostat → MEQUIP…).
  Người dùng đã tự dựng khung PKU trong Excel thật bằng v1.0.25: 0 lỗi công thức, 1.741 dòng hạng mục đều có mã, không ghi đè ô gốc.
- Đã đối chiếu với file làm bằng skill (BNM): sheet P&D, Fire khớp 100% số dòng hạng mục.
- **Điền giá NCC (v1.0.52–1.0.54, `dien_ncc.py`, không AI):** chuẩn vận hành = skill điền giá gốc của người dùng (chat Claude) (người dùng gửi mã 16.12.2026: dien_gia_core / dien_gia_excel). Lấy theo skill đó: nhãn HÃNG-dd.mm ở hàng trống trên dòng giá, giá dạng công thức, hỏi phụ phí, báo giá cập nhật, đối chiếu tổng, đọc PDF. GIỮ bộ khớp của add-in: đã chạy thử bộ ghép của skill kia trên MIS (giá SUPP team điền làm đáp án) – nó tự điền sai 68 ô (không tính ACMV), chạy >15 phút, một dòng báo giá chỉ điền 1 dòng BOQ; add-in 0 ô. MIS v1.0.54: ~3.600 ô đáp án, đúng 2.752, "chắc" 1.899, "chắc" sai 66 (đều do file đáp án ACMV lệch 1 dòng).
- Phần AI chỉ hỗ trợ: nút "Chuyển cho Claude" (v1.0.53) ghi việc còn lại vào sheet TPM_CHO_CLAUDE + câu lệnh cho Claude for Excel (add-in không gọi API).

### Quy tắc chốt gần đây (chi tiết ở SKILL.md)
| Bản | Quy tắc |
|---|---|
| 1.0.18 | Sheet gộp nhiều hệ (mã AUTO: hệ theo tiêu đề mục); form có sẵn cột KL nhà thầu → không chèn cột; cột Vận chuyển; tiêu đề 2 hàng song ngữ |
| 1.0.19 | Thành tiền CĐT "Excluded / by Civil…" → không dựng khung; "Rate only" → có đơn giá, không cộng tổng; hệ số = `IF(mã="",NA(),VLOOKUP…)` (Excel VLOOKUP ô trống trả 0) |
| 1.0.20 | Sheet không phải MEP có MỤC MEP bên trong → mã **PART**: chỉ dựng mục MEP, ô "TỔNG PHẦN MEP" cho INDEX/Summary |
| 1.0.21 | **Thiết bị vệ sinh luôn là MEP, mã SANT** (kể cả nằm trong sheet nội thất); phễu thu giữ FDRD |
| 1.0.22 | Bước 3 add-in: nhóm theo vai trò, mỗi sheet 1 dòng, bấm ▸ mở mã hệ |
| 1.0.23–25 | Pane tự rộng ~460px (≈1/4 màn hình) khi mở; thu 1 lần nếu đang rộng hơn, sau đó giữ bề rộng người dùng kéo |
| 1.0.26 | Bỏ cụm "cơ điện/MEP" chung khi dò hệ, hệ theo tên sheet (ELV/PL/ACMV/FF-FA…); sheet PART theo **phân cấp mục**, mục xây dựng không dựng khung; tiêu đề THÀNH TIỀN WEC ở Summary gộp hàng như cột CĐT |
| 1.0.27 | **Gán mã theo khung MIS VER 01** (người dùng yêu cầu): ~35 luật mới (xem SKILL.md), nhóm bọc cách nhiệt → PINSU/COPINSU/CONINSU, ngữ cảnh mục (máy phát → GEN, LEED, tưới → IRRIGATION), mã LEED vào thư viện, tiêu đề "HỆ THỐNG…" STT công thức đổi hệ, ĐVT "lưu ý" không dựng khung |

| 1.0.28 | Mã người dùng chốt (ưu tiên cao nhất, `_user_rules`): công tắc SSSO, cáp ELV CABE, bơm CTN PPUMP, bơm PCCC FPUMP, quạt FAN, quạt tạo áp/hút khói **FANEI** (thay SMFAN), van cấp nước PCCC FVAL, van PICV **PICVVAL** (mã mới) |
| 1.0.29 | Sửa luật v1.0.28 dò chữ ở bất kỳ đâu trong mô tả (công tắc/ổ cắm/cáp/quạt/bơm) → chỉ dòng BẮT ĐẦU bằng thiết bị đó; module/giám sát = FA; mục XLNT = WTS; trọn gói hồ bơi = SWIMMING. Phát hiện khi so khung dự án thứ hai (alias EHL) với khung nộp chính thức |
| 1.0.30 | Cảnh quan: lỗ thoát nước hông = FDRD, hệ thống tưới = IRRIGATION (hết #N/A); mục "Phần thiết bị" trơn trong sheet gộp/PART không dựng khung (thiết bị sân chơi) |
| 1.0.31 | Dự án thứ ba (alias TGI, file xuất từ Google Sheets): add-in báo "Ghi vào file KHÔNG thành công – internal error". Nguyên nhân: (1) CONCAT thiếu _xlfn. -> thêm tiền tố + bỏ CF #REF! (excel_safe); (2) form Đơn giá/Thành tiền 4 cột có HAO HỤT bị dò lệch -> tham chiếu vòng hàng nghìn ô #VALUE! (sửa _sub_header); (3) add-in tự chèn lại từng sheet khi chèn cả file lỗi. Phép thử [7] form hao hụt + bẫy CONCAT/CF |
| 1.0.32 | Add-in "bấm tạo khung cứ xoay hoài" ở bước quét: bộ chạy Python (worker) treo/sập thì giao diện chờ vô hạn. Nay: bắt lỗi worker, giới hạn thời gian từng lệnh (quét 5', dựng 20'), quá hạn tự khởi động lại + báo đúng bước; giới hạn 2' khi đọc file đang mở; worker báo tiến trình từng giai đoạn. Đã thử trong trình duyệt với BOQ alias TGI: quét 12 giây, dựng 22 giây, 714 dòng 100% có mã |
| 1.0.33 | Đối chiếu khung add-in với khung đã nộp alias TGI: trùng mã 450/603 -> 530/603 (phần lệch còn lại phần lớn là quy ước MIS VER 01 người dùng đã chốt). Gốc lỗi: chữ có dấu tách rời (NFD) -> autocode.norm NFC. Thêm _xludf.CONCAT -> _xlfn. ~20 luật mã (xem SKILL.md). 4 BOQ cũ dựng lại: chỉ đổi dòng 'đào và lấp đất' sang DD* |
| 1.0.34 | HOÀN LẠI ~20 luật mã của 1.0.33 (người dùng: mã add-in là mới nhất, khung nộp cũ không làm chuẩn; đổi luật mã phải được DUYỆT trước). Giữ: NFC cho chữ có dấu tách rời, _xludf.CONCAT -> _xlfn. 4 BOQ cũ trùng từng mã với 1.0.31. Danh sách đề xuất đang chờ duyệt (xem phiên 15.12.2026) |
| 1.0.35 | Người dùng DUYỆT 17 luật mã (đối chiếu khung alias TGI), mục GI D20 = CONDGI (thêm vào thư viện). 4 BOQ cũ: chỉ dòng 'Đào và lấp đất / Excavation and backfill' đổi sang DDE/DDP/DDF. ESTK (duct bank) vẫn chưa có trong thư viện – rơi vào nhóm MÃ MỚI ở INDEX |
| 1.0.36 | Người dùng chốt: giữ ESTK (duct bank), thêm vào thư viện mã (hệ E, PRE*NTP). 5 BOQ thật dựng lại không lỗi công thức |
| 1.0.37 | Người dùng chốt: gộp ESTK vào CONDGI (duct bank + ống luồn GI/thép = CONDGI), bỏ ESTK khỏi thư viện. MIS: 4 dòng duct bank ESTK -> CONDGI; các BOQ khác không đổi |
| 1.0.38 | BOQ alias TLDA (1 sheet có mục PHẦN MEP): cột nhân công ghi 'NC + MTC' không được nhận -> 'Chưa có sheet MEP'. Sửa _sub_header + phép thử [8] |
| 1.0.39 | Sửa tận gốc 'BOQ mới nào cũng lỗi': suy cột theo công thức/vị trí (như người làm giá), mở rộng chữ nhận diện, báo rõ cột thiếu + nhóm 'Cần chọn cột' cho gõ chữ cái cột, rà trước file. Phép thử [9]. 6 BOQ thật dựng lại trùng từng ô. VD sheet LIFT (alias TGI) chỉ có 1 cột đơn giá -> hiện ở 'Cần chọn cột' |
| 1.0.40 | Giữ dấu khi so luật (công tắc/công tác, dầu/đầu). Duyệt: Cầu thu -> FDRD, đế âm -> SSSO. Mục La Mã 'V. Công tác khác' (alias TLDA) được dựng khung. 6 BOQ thật: chỉ 2 dòng đổi mã, đều đúng hơn (EHL tủ điện 'phụ kiện đấu' GEN->DB; PKU 'Đầu dò hồng ngoại' hết GEN). |
| 1.0.41 | Người dùng duyệt BURGLAR: thiết bị trong nhóm báo trộm -> BURGLAR (cáp/ống/vật tư phụ giữ mã riêng). 6 BOQ thật: chỉ 18 dòng nhóm báo trộm alias PKU đổi mã |
| 1.0.42 | Sửa trình bày (alias TLDA): tiêu đề gộp 3 hàng không bị freeze cắt đôi, cột WEC gộp đủ hàng + cùng định dạng tiêu đề, dòng mục lớn ngoài MEP không trắng ở cột WEC. Phép thử [8] mở rộng. 5 BOQ khác không đổi |
| 1.0.43 | Vùng in (form không đặt sẵn) gồm cả các dòng liền sau dòng tổng: THUẾ VAT, SAU THUẾ (alias TLDA), dòng ghi chú (EHL). Phép thử [8] kiểm vùng in |
| 1.0.44 | Người dùng chốt: INDEX/Summary trỏ ô tổng CÓ SẴN (dòng tổng phần MEP của form > dòng TỔNG CỘNG), không tạo ô 'TỔNG PHẦN MEP' khi form có chèn cột WEC. Còn tạo ô riêng chỉ ở form không chèn cột (alias PKU). Ô tổng CĐT trống -> SUBTOTAL |
| 1.0.45 | Bỏ hẳn ô TỔNG PHẦN MEP (cả form không chèn cột, alias PKU) – trỏ dòng TỔNG CỘNG; đã đối chiếu 4 khung mẫu đều trỏ dòng tổng có sẵn |
| 1.0.46 | Người dùng chốt: cát lấp = mã đào đất của hệ (DDE/DDP/DDF), hệ theo chữ trong dòng rồi mới theo mục. TLDA 'Cát lấp hệ thống MEP chờ' -> DDE. 6 BOQ thật không đổi mã dòng nào khác |
| 1.0.47 | Giao diện tối giản kiểu Fluent/Windows 11; chú thích ẩn sau nút (i), Hướng dẫn dạng mục bấm mở. Sửa lỗi ngầm: worker rơi lệnh init -> 4 phút sau tự tắt giữa lúc dựng khung; file hỏng hiện traceback và thay mất file đang làm; khóa chọn file khi đang dựng. Thử chuỗi 6 BOQ thật trong pane: OK |
| 1.0.48 | Người dùng duyệt: dòng quy cách con (chỉ kích thước) chưa có mã lấy mã dòng cha ngay phía trên; mã theo hệ của tên vật tư trong tiêu đề, khác hệ thì để trống. Alias BNM: 22 dòng có mã (LOUVER/VCD/AIRG/DUCT), PKU 6 dòng PICVVAL; MIS/TGI/EHL/TLDA không đổi |
| 1.0.49 | Người dùng chốt mã mới ISN (lưới chắn côn trùng), OCC (chụp lọc khử mùi), FSMJ (mối nối MJ). Danh sách 'Mã cần xem lại' (dòng quy cách có mã khác dòng cha – không tự đổi). Alias BNM: chỉ còn 4 dòng chưa mã (Temperature sensor, Cable/conduits). Đang chờ người dùng duyệt các nhóm trong danh sách xem lại |
| 1.0.50 | Người dùng chốt: NRD, FMNZ, FCO, VCOWL, LOUVER->LOUV; tiêu đề cha đáng tin (van, ống ghi vật liệu, cách nhiệt, louver, lưới chắn…) quyết mã dòng quy cách; sensor/cable chưa mã -> MSENSOR/SUBM. 6 BOQ thật: 0 dòng chưa mã; còn 'Mã cần xem lại' phần lớn là mã hiện tại đúng |
| 1.0.51 | Người dùng chốt SGLS (kính quan sát), PPR trong hệ điều hòa = PPRP, ống inox PCCC giữ FSTK. Hết danh sách mã chưa chắc người dùng cần duyệt |
| 1.0.52 | Điền giá NCC từ báo giá Excel vào SUPP (dien_ncc.py, không AI): khớp theo kích thước/số/mã hiệu/từ khóa/mã vật tư, 'chắc chắn' vs 'cần xem', SUPP trống thấp nhất theo nhóm dòng, nhãn NCC (hãng) dd.mm, hoàn tác. Soát trên MIS_REF (giá team): ~1.900 ô chắc chắn, sai giá ≈ 0. Chưa làm: cụm 'bao gồm', nội suy cáp, PDF trực tiếp (để AI hỗ trợ sau) |
| 1.0.53 | Nút 'Chuyển cho Claude' (tab Điền giá): ghi phần add-in không tự làm (ô cần xem chưa tick, dòng cùng nhóm chưa khớp, hạng mục báo giá chưa dùng) vào sheet TPM_CHO_CLAUDE + câu lệnh dán sẵn cho Claude for Excel (/dien-gia-pro); nút Dọn sheet. Không gọi API, không tốn token phía add-in |
| 1.0.71 | Cộng THÀNH PHẦN của cùng thiết bị (bộ phụ kiện lắp đặt, phí hiệu chuẩn/kiểm định… ngay dưới, cùng SL, ĐVT cái/bộ) vào giá thiết bị; phí chung cả lô vẫn PRELIM; hàng đứng riêng không gộp (người dùng duyệt 17.12.2026). So BOQ thật: không đổi |
| 1.0.70 | Luật co chốt (người dùng 17.12.2026): BOQ tách co ngang/co dọc -> điền đúng từng loại; BOQ chỉ một dòng co -> luôn giá CAO HƠN có thật (an toàn), không bình quân dù KL bằng nhau, không cộng các loại lại; lý do ghi đủ các giá + SL. Ghi chú busway: giá co/đầu nối thường là giá nhân công, chiều dài đã trong mét thanh dẫn. |
| 1.0.69 | BỎ tính giá bình quân (co ngang + co dọc báo giá riêng, BOQ một dòng Elbow): chỉ ghi giá có thật trong báo giá – gợi ý giá cao nhất, cần xem, lý do liệt kê đủ các giá; skill cũng không tự chia tổng tiền cho khối lượng khác (người dùng chốt 17.12.2026). Bản BOQ đã điền trước đó còn 2 ô Elbow dùng bình quân |
| 1.0.68 | Công thức giá luôn ghi số đầy đủ (trước: bình quân co ngang/co dọc ra dạng 2.58e+06; tỷ giá, hệ số, nội suy số lẻ bị rút gọn 6 chữ số) |
| 1.0.67 | Tên hạng mục là chính, KL chỉ tham khảo: bỏ hạ mức vì mã dòng sản phẩm NCC khi BOQ không ghi mã, 3P4W khi BOQ không ghi số cực (so BOQ thật: đúng 370 giữ nguyên, chắc chắn 169→171, không thêm ô sai). Ô thả file: hết tràn ngang khi tên file dài; đọc báo giá mở file 1 lần (file lớn ~14 s, bước khớp giá dùng lại kết quả), báo "đang đọc báo giá…" thay vì đứng ở 90%. Soát 3 tab ở bề rộng 340px: không tràn |
| 1.0.66 | Dòng tiến trình: xong thì giữ 1 giây rồi ẩn (lỗi vẫn giữ tới khi bấm tắt) |
| 1.0.65 | Chọn báo giá là tự đọc Tên NCC / Ngày / Hãng (dien_ncc.quote_meta, hiện nguồn đọc dưới ô); ô thả file kéo–thả có vòng tiến trình (mẫu UI #432, js/dropzone.mjs); thanh trạng thái thành dòng "đang làm" có các bước bấm xem lại, xong gập "… · Ns" (mẫu UI #453, js/thinking.mjs). Thử trên ~38 báo giá thật: ngày đúng ~36, tên NCC đúng ~25 (còn lẫn tên công ty bên nhận khi báo giá chỉ có logo) |
| 1.0.64 | Phân biệt PHÍ (vào PRELIM) và PHỤ KIỆN (cộng thẳng vào thiết bị): thành tiền phụ kiện tính chung thiết bị khi tính hệ số PRELIM (trước bị bỏ sót), thêm từ phí bảo trì/bảo dưỡng/chạy thử/testing; báo "Đối chiếu PRELIM" (tổng sau hệ số so với hàng + phụ phí). Kiểm tra giao diện trong trình duyệt: quét/dựng khung/tải file BOQ giả, Điền giá đầu–cuối qua worker với báo giá OCR giả – không lỗi; chặn lỗi bấm "Tải file về" khi chưa dựng; lời giải thích tab Điền giá cập nhật OCR/phụ kiện/tỷ giá |
| 1.0.63 | Người dùng duyệt "add-in tự đề xuất công thức cộng gộp (cần xem)": vỏ MBA/bộ nguồn phụ là phụ kiện, phụ kiện theo công suất và theo tổng SL nhóm; thiết bị EN/VN theo công suất duy nhất; Dyn11/kV/số tiêu chuẩn không phải mã hiệu; BOQ không ghi cỡ -> cỡ nhỏ nhất (cần xem); ngoặc so với từ chính dòng BOQ. Soát toàn BOQ thật: 370/508 ô trùng giá, 0 ô chắc chắn sai thật. Lưu ý: 1 báo giá MBA ghi giá 2 cỡ ngược so với bản điền gốc – add-in theo chữ báo giá |
| 1.0.62 | Tiếp soát toàn BOQ thật: thêm ~16 ô trùng giá, 0 ô "chắc chắn" sai thật (1 ô chỉ khác hệ số PRELIM). PDF mô tả nhiều dòng (dòng sau dòng giá), cột Q(m3/h) H(m) bảng bơm, m/h = m3/h, Q/H trùng mà khác model -> cần xem, phụ kiện "khớp nối nhanh" cộng vào giá bơm =(a+b) |
| 1.0.61 | Soát TOÀN BỘ BOQ thật (4 sheet, ~30 nhãn NCC, ~508 ô giá đáp án điền bằng skill; file thật ngoài repo): trùng giá 211 -> 344 ô, 0 ô "chắc chắn" sai. **OCR PDF scan trong add-in** (Tesseract.js, 2 lượt chữ + chữ số, ghép theo hàng bảng, đối chiếu thành tiền bị che); ô Tỷ giá + Hệ số nhân thêm (CLI --rate/--mult); ngoại tệ/VND; cột giá 1+2+3; cột quy cách; hạng mục bổ sung = phụ phí; ghép dòng trùng tên theo thứ tự; bình quân co ngang/dọc; cáp không số lõi = 1 lõi; 12,7/22(24)kV; thuật ngữ trong ngoặc; kế thừa cỡ tiêu đề nhóm báo giá |
| 1.0.60 | Soát BOQ thật (sheet Điện, 9 báo giá NCC, so với file người dùng điền bằng skill; file thật để ngoài repo): sửa 5 lỗi khớp – cỡ cáp "1C x 4 mm2"/XP=XLPE/Cu mặc định/XLPE≠PVC/kV trung thế, mã hàng ghép số (XYZ195150), "phi 20mm" không phải phí, cây/2.92m, IP54/Form 2B, tên thiết bị trùng (DB-2.1) -> chắc chắn, EN/VN khớp cỡ+SL -> cần xem. Trùng giá 69 -> 113 ô, chắc chắn 24 -> 68, 0 ô chắc chắn sai. Còn: PDF scan , PDF mô tả nhiều dòng , BOQ không ghi cỡ ("PVC conduit") -> Claude |
| 1.0.59 | Nội suy giá CÁP (theo skill dien-gia-pro A.4) – CHỈ khi người dùng tick/yêu cầu: cùng tiết diện khác lõi (nội suy lõi / chia-nhân lõi), rồi theo tiết diện; cùng báo giá, cùng loại cáp, không ngoại suy; ô chữ đỏ, công thức hiện cách tính, ghi chú NS. Mọi giá nội suy LUÔN hỏi cột ghi: mặc định NCC (cột của NCC có giá gốc, chung nhãn), gõ cột khác (V/SUPP5) -> nhãn (NS). CLI --noi-suy-cap --cot-noi-suy |
| 1.0.58 | Người dùng yêu cầu: báo giá theo cây/ống/thanh/cuộn có ghi chiều dài (1 cây = 8m, dài 5,8m, L=4m, 8m/cây, cuộn 15m) -> tự quy đổi về giá/m của BOQ (=giá/8); theo tấm có kích thước -> giá/m2. Bỏ cụm chiều dài khỏi phép khớp, SL quy đổi khi so KL. Không có quy cách -> vẫn "cần xem" |
| 1.0.57 | Người dùng duyệt 3 luật khớp giá: PRELIM theo phạm vi từng phụ phí (phí có tên đối tượng chỉ nhân cho hạng mục có các từ đó), ĐVT khác nhóm -> cần xem, một dòng báo giá – một dòng BOQ (trừ tổng KL = SL báo giá; báo giá không SL thì không phân xử). Đính chính: skill điền giá gốc (DIEN GIA.txt) nằm trên CHÍNH tài khoản này, không phải tài khoản kia. Bảng soát MIS (đơn giá không SL, cùng ĐVT) không đổi |
| 1.0.56 | Đối chiếu file "DIEN GIA.txt" (bản mới skill điền giá gốc (chat Claude)): cảnh báo báo giá (hiệu lực, MOQ, ước lượng, VAT mâu thuẫn), ghi chú SL báo giá ≠ KL BOQ, phụ phí thêm kiểm định/hiệu chuẩn/commissioning, tổng người dùng nhập (--total), --sheets, CLI không ghi đè file gốc (_dienGia.xlsx), nhãn 1 dòng. SKILL.md: nguyên tắc vàng, khác đơn vị (=giá/2.92), bình quân co ngang/dọc, gộp hệ/cụm, nhiều dòng BOQ chung 1 dòng (tổng SL), cỡ gần nhất chỉ khi tổng SL khớp, PRELIM theo phạm vi, "cột mới"/VE, báo cáo theo nhóm ô |
| 1.0.55 | Rà skill điền-giá so với add-in: SKILL.md viết lại – bảng "khi nào làm gì", 3 cách chạy (add-in / Claude chạy Python / **Claude for Excel thao tác trực tiếp** theo quy tắc chữ), bổ sung từ skill điền giá gốc (chat Claude): không ghi FROM RATE khi điền giá NCC, lệch tổng thì DỪNG, PDF scan đọc ảnh, phụ phí cộng thẳng `=a+b`, gộp dòng/nhiều bộ, không đụng viền nhãn, xác minh trước khi báo xong. `dien_ncc.py`: CLI đủ tùy chọn (PDF qua pdfplumber/pypdf, --fee prelim, --update, --discount, --suffix, --apply/--include) + `apply_plan` ghi giống add-in; câu lệnh "Chuyển cho Claude" gọi `/dien-gia` (trước gọi nhầm /dien-gia-pro). Phép thử [3b] mở rộng |
| 1.0.54 | Điền giá NCC theo chuẩn skill điền giá gốc (chat Claude): đọc báo giá PDF có chữ (pdf.js tách dòng, SL×giá=tiền, vá chữ số tách), đối chiếu từng dòng + tổng (lệch -> cần xem), khớp thêm mã thiết bị / Q-H bơm / SL phân xử, nhãn HÃNG-dd.mm ở hàng trống ngay trên dòng giá (NCC/HÃNG khi ≥2 NCC cùng hãng, đuôi chiết khấu/hậu tố), giá dạng công thức =số, hỏi phụ phí (PRELIM round 2 số), báo giá cập nhật ghi đè cột cũ. Thử PDF đầu-cuối trong tests [3c] |

## Việc dở / ý tưởng tiếp theo
- EHL (alias): khung add-in v1.0.29 so với khung nộp chính thức của người dùng – còn lệch QUY ƯỚC (khung nộp EHL khác khung MIS VER 01):
  CONDPVC không tách theo hệ, tủ/bình chữa cháy = FEQUIP, cáp nguồn ELV/ĐHKK = CABS, cáp tín hiệu báo cháy = CABE,
  cáp âm thanh = PA, louver = AIRG, quạt trần = SSSO. **Người dùng chốt 15.12.2026: GIỮ THEO MIS VER 01** (không đổi theo EHL).
- v1.0.28 đã push, `npm test` 23/23 (phép thử gán mã 70 trường hợp). Chờ người dùng chạy lại MIS bằng add-in (đóng/mở pane) và xác nhận.
- 15.12.2026: người dùng tạo lại khung MIS bằng add-in v1.0.28 – 0 lỗi công thức, trùng từng ô với bản dựng cục bộ;
  người dùng đã tự kiểm mã sheet Lifts: ổn. Không còn việc dở cho MIS.
- Cách so mã với file chuẩn: script so theo mô tả (Code1_Sys hàng 9) – viết lại khi cần, không commit file thật.
- **Điền giá NCC v1.0.54 chưa chạy trong Excel thật** (ghi công thức + #,##0, comment hãng, ghi đè khi báo giá cập nhật, pdf.js tải từ CDN trong WebView). Chờ người dùng thử với báo giá thật (Excel + PDF) và gửi ảnh nếu lỗi.
- Chưa làm (để Claude qua "Chuyển cho Claude"): cụm "bao gồm" =a+b (VD module tủ trung thế + bộ nguồn phụ, sum module RMU), báo giá gộp nhiều bộ cho nhiều dòng BOQ, phụ phí "cộng thẳng vào từng dòng", nội suy ngoài cáp.
- Soát toàn BOQ thật v1.0.63 còn thiếu ~120 ô: module tủ trung thế (ghép thứ tự + cộng LA từng module), RMU sum, ống PVC BOQ không ghi cỡ (người dùng chọn D20), PDF bơm (đọc tổng lệch), PDF mô tả nhiều dòng (tiếp địa), máy biến áp + vỏ IP21 (=a+b). Harness ở scratchpad (không commit) – viết lại khi cần.
- PRELIM giữ chia cho hàng ĐÃ KHỚP (tổng sau PRELIM = hàng đã khớp + phụ phí, chỉ lệch do làm tròn); add-in báo số hạng mục chưa khớp để người dùng khớp thêm rồi chạy lại.
- OCR mới thử trong trình duyệt (tests/ocr_probe.html, báo giá giả) + phép so; chưa thử trong Excel thật.
- Câu lệnh handoff gọi `/dien-gia` (tên skill trong repo, từ 1.0.55). Claude for Excel cần skill `dien-gia` bản mới: tải `dist/dien-gia.zip` lên claude.ai (Settings → Capabilities → Skills) thay bản cũ. Chưa thử skill trong Claude for Excel thật.

## Nhật ký phiên
- 16.12.2026 (tài khoản 1, tiếp): v1.0.61 – soát toàn BOQ thật 4 sheet, OCR PDF scan, tỷ giá/hệ số, nhiều luật khớp (xem bảng).
- 15.12.2026 (tài khoản 1): v1.0.19 → v1.0.25 (Excluded/Rate only, PART, SANT, giao diện bước 3, bề rộng pane); lập sổ bàn giao này. Chuyển sang tài khoản 2.
- 15.12.2026 (tài khoản 2): v1.0.26 – soát BOQ MIS người dùng chạy bằng add-in so với khung chính thức VER 01; sửa nhận hệ theo tên sheet, PART phân cấp, gộp tiêu đề WEC ở Summary. v1.0.27 – đổi luật gán mã theo VER 01.
- 16.12.2026 (tài khoản 1): v1.0.55 – rà toàn bộ quy tắc điền giá add-in ↔ skill điền-giá, bổ sung SKILL.md + CLI dien_ncc.py.
- 16.12.2026: v1.0.51 (PPRP, SGLS, HDPEP PCCC) → v1.0.52 điền giá NCC từ báo giá Excel (không AI) → v1.0.53 nút Chuyển cho Claude → v1.0.54 điền giá theo chuẩn skill điền giá gốc (chat Claude) (PDF, đối chiếu tổng, nhãn, công thức, phụ phí, báo giá cập nhật). Kiểm thử 38/38 (có [3c] PDF đầu-cuối, cần LibreOffice + pdfjs-dist trong tests).

## Môi trường thử trên máy chủ repo (không có trong repo)
- File BOQ thật + kết quả thử nằm ở thư mục `THU-ADDIN` **cạnh** thư mục repo (ngoài git). Không bao giờ chép vào repo.
- Lệnh hay dùng (xem thêm CLAUDE.md):
  - `cd tests && npm install && npm test` – bộ hồi quy (phải 0 lỗi trước khi push).
  - `node tests/build-real.mjs <BOQ.xlsx> <ra.xlsx> yes|no` – dựng thử file thật + đếm lỗi công thức sau khi LibreOffice tính lại.
  - `node tests/pyrun.mjs <a.xlsx> <script.py> [b.xlsx]` – soi/so sánh 2 file (`/work/in.xlsx`, `/work/b.xlsx`).
  - Xem giao diện: `node tests/serve.mjs` → `http://localhost:8080/addin/taskpane.html?debug`; nạp file bằng `window.__tpm.loadBoq(bytes, name)`.
- Phát hành: tăng `VERSION` + `version` trong `.claude-plugin/marketplace.json`, `plugins/*/.claude-plugin/plugin.json` → commit → push `main` → GitHub Pages cập nhật ~1–2 phút (kiểm `…/tpm-tender-mep/VERSION`). Người dùng chỉ cần đóng/mở lại pane.
