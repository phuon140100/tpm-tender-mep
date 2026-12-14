# TPM Tender MEP – add-in Excel + skill làm giá MEP

Add-in Excel dựng **khung làm giá MEP** và **chọn giá** – chạy đúng cùng một bộ mã với 2 skill Claude **khung-boq** và **điền-giá**. Sửa skill trên GitHub là add-in tự cập nhật theo.

- Không cần cài Python, Node hay máy chủ. Chỉ cần Excel (Microsoft 365 / 2021 / 2024 trên Windows) và mạng.
- File gốc không bao giờ bị sửa: kết quả tạo khung mở thành file mới, bạn tự chọn nơi lưu.

## Cài đặt (Windows) – 1 lần
Mở **PowerShell** và chạy (giữa chừng hiện hộp UAC → bấm **Yes**):

```powershell
irm https://phuon140100.github.io/tpm-tender-mep/install/cai-dat.ps1 | iex
```

Hoặc tải [`install/cai-dat.cmd`](install/cai-dat.cmd) rồi bấm đúp. Sau đó **làm 1 lần duy nhất**:
1. Đóng hết Excel rồi mở lại.
2. **Home → Add-ins → More Add-ins → tab SHARED FOLDER → TPM Tender MEP → Add**.
3. Từ đó nút **Khung & Giá** (nhóm *TPM Tender*) luôn nằm sẵn trên tab Home mỗi lần mở Excel.

Script tạo thư mục chia sẻ `\\<tên máy>\TPMAddin` chỉ chứa `manifest.xml`, **chỉ tài khoản Windows của bạn đọc được** (cần quyền Administrator 1 lần để tạo). Nếu bấm No ở hộp UAC: vẫn cài được kiểu *Developer Add-ins* nhưng phải chọn lại add-in mỗi lần mở Excel (Insert → My Add-ins → Developer Add-ins).

Gỡ bỏ: `irm https://phuon140100.github.io/tpm-tender-mep/install/go-bo.ps1 | iex`

> Excel trên web / Mac: Insert → Add-ins → *Upload My Add-in* → chọn file [`addin/manifest.xml`](addin/manifest.xml).

## Sử dụng
**Tab Tạo khung** (= skill khung-boq)
1. *Chọn file BOQ…* của CĐT (hoặc *Dùng file đang mở* – nhớ Lưu trước).
2. Kiểm tra thông tin dự án, hệ số (mặc định W Rate 1,17 · W-PRELIM 1,03 · NTP 1,12 · WEC 1,02 · PRE 1,05 · HS_TK 1,00).
3. Xác nhận vai trò từng sheet (MEP + mã hệ / tổng hợp / giữ nguyên / XÓA – chỉ xóa khi bạn chọn).
4. Trả lời **bắt buộc**: có tạo sheet RATE không; chọn cách dọn defined name.
5. *Dựng khung* → *Mở file kết quả trong Excel* → Lưu vào thư mục riêng (không để chung thư mục gửi NCC).

**Tab Điền giá** (= skill điền-giá, Phần E/F/G): mở file đã dựng khung → chọn phạm vi → *Xem trước* (ô sẽ ghi, ô cần hỏi, dòng chưa có giá, vật tư phụ, ô có MAX/ROUND) → *Áp dụng*. Có nút *Hoàn tác lần áp dụng*. Nội suy giá (Phần H) vẫn làm bằng skill.

## Cập nhật
Add-in luôn tải mã mới nhất từ GitHub mỗi lần mở pane – không cần cài lại (trừ khi `addin/manifest.xml` thay đổi).

## Dùng skill trong Claude
- **Claude Code / Claude desktop (Code):** `/plugin marketplace add phuon140100/tpm-tender-mep`, rồi `/plugin install khung-boq@tpm-tender-mep` và `/plugin install dien-gia@tpm-tender-mep`. Gọi bằng `/khung-boq:khung-boq`, `/dien-gia:dien-gia`. Cập nhật: `/plugin marketplace update tpm-tender-mep`.
- **claude.ai:** chạy `tools/dong-goi-skill.ps1` để tạo `dist/khung-boq.zip`, `dist/dien-gia.zip`, rồi tải lên mục Skills.

## Phát triển
Đọc [CLAUDE.md](CLAUDE.md). Kiểm thử: `cd tests && npm install && npm test` (cần LibreOffice để tính lại công thức). Xem thử giao diện: `node tests/serve.mjs` → `http://localhost:8080/addin/taskpane.html?debug`.
