// Icon add-in = biểu tượng TPM Tender của họ ứng dụng TPM (chữ T trắng trên tấm chàm + tờ lưới bảng tính).
// Nguồn duy nhất: repo tpm-qs-mep, thư mục thuong_hieu/ (ho_ung_dung.json + tao_bo_nhan_dien.py) – đổi màu / hình ở đó,
// chạy tao_bo_nhan_dien.py, rồi chạy file này để chép sang add-in:
//   cd tests && node ve-icon.mjs [đường dẫn thuong_hieu/tender]
import { copyFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { loadPyodide } from "pyodide";
import { readFile, writeFile } from "node:fs/promises";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const SRC = process.argv[2] || "D:/07. PHUONG_WEC/02. PHAN MEM QS/tpm-qs-mep/thuong_hieu/tender";
const OUT = path.join(ROOT, "addin", "assets");
for (const s of [16, 32, 64, 128]) await copyFile(path.join(SRC, `tender_${s}.png`), path.join(OUT, `icon-${s}.png`));
await copyFile(path.join(SRC, "tender.svg"), path.join(OUT, "icon.svg"));
// 80 px (ribbon lớn) thu nhỏ từ bản 1024
const py = await loadPyodide();
await py.loadPackage("pillow");
py.FS.writeFile("/a.png", await readFile(path.join(SRC, "tender_1024.png")));
await py.runPythonAsync(`from PIL import Image\nImage.open('/a.png').resize((80, 80), Image.LANCZOS).save('/icon-80.png')`);
await writeFile(path.join(OUT, "icon-80.png"), py.FS.readFile("/icon-80.png"));
console.log("ok");
