// Vẽ icon add-in theo ĐÚNG biểu tượng chữ T của thương hiệu TPM (bản gốc: PhanMemTenderMEP/tpm/tai_nguyen/tao_bieu_tuong.py,
// hàm ve_T – nền vàng #F4E06E bo góc rx=52/256, chữ T đen #26241F, tọa độ khung 256x256).
//   cd tests && node ve-icon.mjs
import { loadPyodide } from "pyodide";
import { writeFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const py = await loadPyodide();
await py.loadPackage("pillow");
await py.runPythonAsync(`
from PIL import Image, ImageDraw
VANG = '#F4E06E'; MUC = '#26241F'
T = [(34, 58), (222, 58), (198, 102), (152, 102), (152, 190), (104, 218), (104, 102), (58, 102)]
def ve_T(n, nen=True):
    k = n / 256 * 4; W = int(256 * k)
    im = Image.new('RGBA', (W, W), (0, 0, 0, 0)); d = ImageDraw.Draw(im)
    if nen: d.rounded_rectangle([0, 0, W - 1, W - 1], radius=52 * k, fill=VANG)
    d.polygon([(x * k, y * k) for x, y in T], fill=MUC)
    return im.resize((n, n), Image.LANCZOS)
for s in (16, 32, 64, 80, 128):
    ve_T(s).save(f'/icon-{s}.png')
`);
for (const s of [16, 32, 64, 80, 128])
  await writeFile(path.join(ROOT, "addin", "assets", `icon-${s}.png`), py.FS.readFile(`/icon-${s}.png`));
await writeFile(path.join(ROOT, "addin", "assets", "icon.svg"),
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256"><rect width="256" height="256" rx="52" fill="#F4E06E"/>' +
  '<polygon points="34,58 222,58 198,102 152,102 152,190 104,218 104,102 58,102" fill="#26241F"/></svg>');
console.log("ok");
