# TIẾN ĐỘ – sổ bàn giao giữa các phiên / tài khoản Claude

> Chủ repo dùng **luân phiên 2 tài khoản Claude**. Mỗi phiên làm việc:
> 1. **Đầu phiên:** đọc `CLAUDE.md` (quy tắc) rồi file này (đang ở đâu), chạy `git pull`.
> 2. **Cuối phiên (hoặc khi người dùng báo sắp hết token):** cập nhật mục "Trạng thái" + "Việc dở" bên dưới, commit + push.
> Không ghi tên dự án/khách hàng, số liệu, đường dẫn cá nhân vào đây (repo có thể công khai) – chỉ ghi gọi tắt.

## Trạng thái (cập nhật 15.12.2026 – v1.0.25)
- Add-in chạy ổn trên 2 BOQ thật (gọi tắt **BNM** – 1 hệ/sheet, và **PKU** – nhiều hệ/sheet, form song ngữ có cột KL nhà thầu).
  Người dùng đã tự dựng khung PKU trong Excel thật bằng v1.0.25: 0 lỗi công thức, 1.741 dòng hạng mục đều có mã, không ghi đè ô gốc.
- Đã đối chiếu với file làm bằng skill (BNM): sheet P&D, Fire khớp 100% số dòng hạng mục.

### Quy tắc chốt gần đây (chi tiết ở SKILL.md)
| Bản | Quy tắc |
|---|---|
| 1.0.18 | Sheet gộp nhiều hệ (mã AUTO: hệ theo tiêu đề mục); form có sẵn cột KL nhà thầu → không chèn cột; cột Vận chuyển; tiêu đề 2 hàng song ngữ |
| 1.0.19 | Thành tiền CĐT "Excluded / by Civil…" → không dựng khung; "Rate only" → có đơn giá, không cộng tổng; hệ số = `IF(mã="",NA(),VLOOKUP…)` (Excel VLOOKUP ô trống trả 0) |
| 1.0.20 | Sheet không phải MEP có MỤC MEP bên trong → mã **PART**: chỉ dựng mục MEP, ô "TỔNG PHẦN MEP" cho INDEX/Summary |
| 1.0.21 | **Thiết bị vệ sinh luôn là MEP, mã SANT** (kể cả nằm trong sheet nội thất); phễu thu giữ FDRD |
| 1.0.22 | Bước 3 add-in: nhóm theo vai trò, mỗi sheet 1 dòng, bấm ▸ mở mã hệ |
| 1.0.23–25 | Pane tự rộng ~460px (≈1/4 màn hình) khi mở; thu 1 lần nếu đang rộng hơn, sau đó giữ bề rộng người dùng kéo |

## Việc dở / ý tưởng tiếp theo
- Không có việc dở. Mọi thay đổi tới v1.0.25 đã push, `npm test` 22/22.
- Người dùng đã xác nhận: bề rộng pane ~460px "vừa rồi"; giao diện bước 3 dạng nhóm OK; khung PKU dựng trong Excel thật OK.
- Chờ yêu cầu mới. Gợi ý nếu cần làm thêm: thử thêm BOQ form khác (mỗi lỗi gặp → bẫy giả lập trong `tests/make_fixture.py`).

## Nhật ký phiên
- 15.12.2026 (tài khoản 1): v1.0.19 → v1.0.25 (Excluded/Rate only, PART, SANT, giao diện bước 3, bề rộng pane); lập sổ bàn giao này. Chuyển sang tài khoản 2.

## Môi trường thử trên máy chủ repo (không có trong repo)
- File BOQ thật + kết quả thử nằm ở thư mục `THU-ADDIN` **cạnh** thư mục repo (ngoài git). Không bao giờ chép vào repo.
- Lệnh hay dùng (xem thêm CLAUDE.md):
  - `cd tests && npm install && npm test` – bộ hồi quy (phải 0 lỗi trước khi push).
  - `node tests/build-real.mjs <BOQ.xlsx> <ra.xlsx> yes|no` – dựng thử file thật + đếm lỗi công thức sau khi LibreOffice tính lại.
  - `node tests/pyrun.mjs <a.xlsx> <script.py> [b.xlsx]` – soi/so sánh 2 file (`/work/in.xlsx`, `/work/b.xlsx`).
  - Xem giao diện: `node tests/serve.mjs` → `http://localhost:8080/addin/taskpane.html?debug`; nạp file bằng `window.__tpm.loadBoq(bytes, name)`.
- Phát hành: tăng `VERSION` + `version` trong `.claude-plugin/marketplace.json`, `plugins/*/.claude-plugin/plugin.json` → commit → push `main` → GitHub Pages cập nhật ~1–2 phút (kiểm `…/tpm-tender-mep/VERSION`). Người dùng chỉ cần đóng/mở lại pane.
