# CLAUDE.md – quy tắc làm việc với repo `tpm-tender-mep`

Repo này chứa **2 skill** của team Tender MEP – WEC và **add-in Excel** chạy CHÍNH mã của 2 skill đó.
Chủ repo: GitHub `phuon140100`. Bất kỳ tài khoản Claude nào (Claude Code, claude.ai…) làm việc trên repo đều phải theo file này.

> **Đầu mỗi phiên đọc thêm `TIEN-DO.md`** (sổ bàn giao – chủ repo dùng luân phiên nhiều tài khoản Claude). Cuối phiên hoặc khi người dùng báo sắp hết token: cập nhật `TIEN-DO.md`, commit + push.

## Cấu trúc
| Đường dẫn | Vai trò |
|---|---|
| `plugins/khung-boq/skills/khung-boq/SKILL.md` + `scripts/*.py` | Skill **khung-boq** (dựng khung làm giá). `scripts/` là NGUỒN DUY NHẤT của quy tắc tạo khung. |
| `plugins/dien-gia/skills/dien-gia/SKILL.md` + `scripts/chon_gia.py`, `scripts/dien_ncc.py`, `scripts/gui_gia.py` | Skill **điền-giá** (gửi giá – hoàn thiện hồ sơ gửi CĐT: `gui_gia.py`; chọn giá P/Q, vật tư phụ, rà MAX/ROUND – `chon_gia.py`; điền giá NCC từ báo giá Excel/PDF vào SUPP, không AI – `dien_ncc.py`; `addin/js/pdftext.mjs` chỉ tách chữ PDF theo dòng). Hai file này là NGUỒN DUY NHẤT. |
| `addin/` | Add-in Excel (web tĩnh trên GitHub Pages). `js/worker.mjs` tải các file `.py` ở trên và chạy bằng Pyodide. `js/app.mjs` CHỈ hỏi – hiển thị – đọc/ghi Excel, KHÔNG chứa quy tắc nghiệp vụ. `js/cfg.mjs` ghép câu trả lời (Bước 2 của skill) thành cfg. |
| `tests/` | Bộ kiểm thử hồi quy chạy đúng runtime của add-in (Pyodide) + LibreOffice. |
| `install/` | Script cài add-in cho Windows (đăng ký manifest vào Excel). |
| `.claude-plugin/marketplace.json` | Cho phép cài 2 skill bằng Claude Code: `/plugin marketplace add phuon140100/tpm-tender-mep`. |
| `VERSION` | Phiên bản chung (hiện trên add-in). |

## Nguyên tắc bắt buộc
1. **Một nguồn mã.** Sửa quy tắc tạo khung/chọn giá thì sửa trong `scripts/*.py` của skill; add-in tự dùng bản mới sau khi đẩy lên GitHub (Pages cập nhật ~1–2 phút, người dùng chỉ cần đóng/mở lại pane). Không viết lại quy tắc bằng JavaScript trong `addin/`.
2. **SKILL.md và mã phải khớp.** Mỗi thay đổi hành vi: cập nhật mục tương ứng trong SKILL.md (ghi ngày chốt `dd.mm.yyyy`) cùng lúc với mã.
3. **Không phá tính năng đã ổn định.** Mỗi lỗi sửa xong phải có phép thử mới trong `tests/checks.py` (hoặc `tests/run.mjs`). KHÔNG xóa/nới phép thử cũ trừ khi chủ repo yêu cầu đổi chính quy tắc đó. Trước khi commit: `cd tests && npm install && npm test` phải **0 lỗi** (CI GitHub Actions chạy lại trên mỗi lần push).
4. **Không bịa, không tự quyết thay người dùng:** không tự điền/chọn giá ngoài quy tắc điền-giá, không tự xóa sheet, không có giá trị mặc định cho câu "có tạo sheet RATE không" (bắt buộc hỏi), không tự chọn nơi lưu file.
5. **Repo có thể công khai:** KHÔNG commit file dự án thật (BOQ CĐT, báo giá NCC, hồ sơ thầu), thông tin cá nhân, mật khẩu/khóa. Dữ liệu thử dùng `tests/make_fixture.py` (BOQ giả lập) – thêm bẫy mới vào đó khi gặp lỗi ở file thật.
6. Phiên bản Pyodide phải giống nhau ở `addin/js/pyrt.mjs` (`PYODIDE_VERSION`) và `tests/package.json`. openpyxl được đóng gói sẵn ở `addin/vendor/` (đổi bản thì đổi cả danh sách `WHEELS` trong `pyrt.mjs`).

## Thử trên file BOQ thật (KHÔNG commit file thật – để ngoài repo)
- `node tests/build-real.mjs <BOQ.xlsx> <ra.xlsx> yes|no` – quét + dựng khung bằng đúng runtime/cfg mặc định của add-in, in báo cáo, cảnh báo và lỗi công thức sau khi LibreOffice tính lại.
- `node tests/pyrun.mjs <BOQ.xlsx> <script.py>` – chạy script Python soi file (file nằm ở `/work/in.xlsx`).
- Mở file kết quả bằng **Excel thật** một lần: LibreOffice bỏ qua một số lỗi XML mà Excel coi là "file hỏng" (VD sheetView – lỗi 14.12.2026).
- Lỗi gặp ở file thật → thêm bẫy GIẢ LẬP vào `make_fixture.py` (không chép số liệu/tên dự án thật).

## Logo / icon
- Icon = biểu tượng **TPM Tender** của họ ứng dụng TPM (19.12.2026: chữ T trắng trên tấm chàm `#4C5BD4` + tờ lưới bảng tính; trước là chữ T đen nền vàng). Họ TPM: T Tender = add-in này · B BIM = phần mềm cửa sổ IFC/3D/4D · Q QS · S Site. Nguồn duy nhất: repo `tpm-qs-mep/thuong_hieu/` (`ho_ung_dung.json`, `tao_bo_nhan_dien.py`). Chép sang add-in: `cd tests && node ve-icon.mjs`.
- Excel lưu đệm icon ribbon theo URL: đổi icon thì tăng `?v=` ở mọi URL icon trong `addin/manifest.xml` + tăng `<Version>`; máy đã cài chạy lại lệnh cài. Nếu ribbon vẫn icon cũ: đóng hết Excel, xóa `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\AppCommands\...\b8e47848-…` rồi Add lại 1 lần từ tab SHARED FOLDER.

## Quy trình sửa (copy làm checklist)
1. Đọc SKILL.md + file `.py` liên quan; tái hiện lỗi bằng một phép thử trong `tests/` (thêm bẫy vào `make_fixture.py` nếu cần).
2. Sửa `scripts/*.py`. Cập nhật SKILL.md.
3. `cd tests && npm test` → 0 lỗi. Xem thử giao diện nếu có đổi add-in: `node tests/serve.mjs` rồi mở `http://localhost:8080/addin/taskpane.html?debug`.
4. Tăng `VERSION` (và `version` trong `.claude-plugin/marketplace.json`, `plugins/*/.claude-plugin/plugin.json`; `<Version>` trong `addin/manifest.xml` CHỈ khi đổi manifest – khi đó người dùng phải chạy lại script cài).
5. Commit (tiếng Việt, nêu quy tắc nào đổi) và push lên `main`.
6. Nếu người dùng dùng skill qua claude.ai: chạy `tools/dong-goi-skill.ps1` để tạo file zip trong `dist/` cho họ tải lên lại.

## Bố cục khung chuẩn (để đối chiếu nhanh)
Form CĐT A:L (sau khi chèn KL WEC, Thành tiền WEC) → đệm M → vùng làm việc N:AJ:
N:O UNIT RATE SELECTED · P:Q FROM RATE SHEET · R:X SUPP1–7 · Y:Z SUBC1 · AA:AB SUBC2 · AC:AD SUBC3 · AE RATE ROW · AF Code1_Sys · AG Code2_Mat · AH Code3_SELECT · AI:AJ FOR SUMIF (không RATE: bỏ RATE ROW + Code2_Mat → AE Code1_Sys · AF Code3_SELECT · AG:AH FOR SUMIF). Hàng 1–2: N W Rate · O Sub buy · P WEC buy · Q Subc_prelim,NC (không còn ô Hệ số giá TK – bỏ 15.12.2026). Freeze A10. INDEX rồi RATE ở cuối workbook.
`chon_gia.py` nhận cột theo TIÊU ĐỀ (không cứng chữ cái), nên dùng được cả khung cũ (SUBC1 LABOR = AB) lẫn khung mới (SUBC1 LABOR = Z).
