// Dựng khung trên MỘT file BOQ thật bằng đúng runtime + cfg mặc định của add-in (không commit file thật):
//   node build-real.mjs <input.xlsx> <output.xlsx> [rate=yes|no]
// In: kết quả quét, báo cáo dựng, các ô lỗi công thức sau khi LibreOffice tính lại (nếu có LibreOffice).
import { loadPyodide } from "pyodide";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import { existsSync } from "node:fs";
import { execFileSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { boot, scanWorkbook, buildFrame } from "../addin/js/pyrt.mjs";
import { makeCfg, defaultRoles } from "../addin/js/cfg.mjs";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, "..");
const [inp, outp, rateArg = "yes"] = process.argv.slice(2);
const { py } = await boot(loadPyodide, async (p) => new Uint8Array(await readFile(path.join(ROOT, p))), { log: () => {} });
py.FS.writeFile("/work/checks.py", await readFile(path.join(HERE, "checks.py")));
await py.runPythonAsync(`import sys; sys.path.insert(0, "/work"); import checks`);
const bytes = new Uint8Array(await readFile(inp));
const scan = await scanWorkbook(py, bytes);
for (const s of scan.sheets) console.log(`${s.sheet.padEnd(18)} ${s.kind.padEnd(9)} ${s.system || ""}`);
const roles = defaultRoles(scan);
const { cfg, errors, warnings } = makeCfg(scan, { project_name: "THU", revision_label: "R1", rate_sheet: rateArg === "yes", roles, factors: {} });
if (warnings?.length) console.log("WARN:", warnings);
if (!cfg) { console.log("CFG ERR:", errors); process.exit(1); }
py.FS.writeFile("/work/input.xlsx", bytes);
const built = await buildFrame(py, cfg);
await writeFile(outp, built.bytes);
const r = built.report;
console.log(JSON.stringify({ sheets: r.sheets, total: r.total, start: r.workspace_start, total_rows: r.total_rows }, null, 0));
console.log("warn:", (r.log.warn || []).length, (r.log.warn || []).slice(0, 25));
console.log("info:", r.log.info);
await writeFile(outp.replace(/\.xlsx$/i, "_log.json"), JSON.stringify(r.log, null, 1));   // nhật ký đầy đủ (nocode, doubt…) để rà
const SO = ["C:/Program Files/LibreOffice/program/soffice.exe", "/usr/bin/soffice"].find(existsSync);
if (SO) {
  const dir = path.join(path.dirname(outp), "recalc"); await mkdir(dir, { recursive: true });
  execFileSync(SO, ["--headless", "--norestore", "--calc", "--convert-to", "xlsx", "--outdir", dir, outp], { stdio: "ignore", timeout: 600000 });
  py.FS.writeFile("/work/v.xlsx", new Uint8Array(await readFile(path.join(dir, path.basename(outp)))));
  const errs = JSON.parse(await py.runPythonAsync(`import json; json.dumps(checks.errors_in("/work/v.xlsx"))`));
  console.log("formula errors after recalc:", errs.length, errs.slice(0, 30));
}
