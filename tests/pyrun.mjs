// Công cụ soi file thật bằng ĐÚNG runtime của add-in (không thuộc bộ kiểm thử, không commit file thật):
//   node pyrun.mjs <file.xlsx> <script.py> [file2.xlsx]   (file2 -> /work/b.xlsx, để so sánh 2 file)
// Trong script: file nằm ở /work/in.xlsx; các module skill (inventory, build_pricing, chon_gia…) đã import được.
import { loadPyodide } from "pyodide";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { boot } from "../addin/js/pyrt.mjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const [file, script, file2] = process.argv.slice(2);
const { py } = await boot(loadPyodide, async (p) => new Uint8Array(await readFile(path.join(ROOT, p))), { log: () => {} });
py.FS.writeFile("/work/in.xlsx", new Uint8Array(await readFile(file)));
if (file2) py.FS.writeFile("/work/b.xlsx", new Uint8Array(await readFile(file2)));
console.log(await py.runPythonAsync(await readFile(script, "utf8")));
