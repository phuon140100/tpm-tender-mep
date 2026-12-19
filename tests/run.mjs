// Bộ kiểm thử hồi quy: chạy ĐÚNG runtime của add-in (Pyodide + file .py của skill) trên BOQ giả lập.
//   cd tests && npm install && npm test
// Cần LibreOffice (soffice) để tính lại công thức; không có thì bỏ qua các bước tính lại (báo SKIP).
import { loadPyodide } from "pyodide";
import { readFile, writeFile, mkdir, rm } from "node:fs/promises";
import { existsSync } from "node:fs";
import { execFileSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { boot, scanWorkbook, buildFrame } from "../addin/js/pyrt.mjs";
import { makeCfg, defaultRoles } from "../addin/js/cfg.mjs";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(HERE, "..");
const OUT = path.join(HERE, "out");
let failed = 0, passed = 0;
const ok = (m) => { passed++; console.log("  ✔ " + m); };
const bad = (m, e) => { failed++; console.log("  ✘ " + m + "\n      " + String(e && e.message || e).split("\n").slice(-6).join("\n      ")); };

function soffice() {
  for (const c of ["C:/Program Files/LibreOffice/program/soffice.exe", "C:/Program Files (x86)/LibreOffice/program/soffice.exe", "/usr/bin/soffice", "/usr/bin/libreoffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"])
    if (existsSync(c)) return c;
  return null;
}
const SOFFICE = soffice();
function recalc(file) {
  const dir = path.join(OUT, "recalc");
  execFileSync(SOFFICE, ["--headless", "--norestore", "--calc", "--convert-to", "xlsx", "--outdir", dir, file], { stdio: "ignore", timeout: 300000 });
  return path.join(dir, path.basename(file));
}

async function main() {
  await rm(OUT, { recursive: true, force: true });
  await mkdir(OUT, { recursive: true });
  const { py, info } = await boot(loadPyodide, async p => new Uint8Array(await readFile(path.join(ROOT, p))), { log: m => console.log("· " + m) });
  console.log("Runtime:", JSON.stringify(info));
  py.FS.writeFile("/work/make_fixture.py", await readFile(path.join(HERE, "make_fixture.py")));
  py.FS.writeFile("/work/checks.py", await readFile(path.join(HERE, "checks.py")));
  await py.runPythonAsync(`import sys; sys.path.insert(0, "/work"); import make_fixture, checks; make_fixture.main("/work/fixture.xlsx")`);
  const fixture = py.FS.readFile("/work/fixture.xlsx");
  await writeFile(path.join(OUT, "fixture.xlsx"), fixture);

  // host <-> pyodide
  const toPy = async (file, as) => py.FS.writeFile(as, new Uint8Array(await readFile(file)));
  const toHost = async (as, file) => writeFile(file, py.FS.readFile(as));
  const call = async (code) => py.runPythonAsync(code);

  console.log("\n[1] Quét file (inventory.scan)");
  const scan = await scanWorkbook(py, fixture);
  try { py.globals.set("SCAN", JSON.stringify(scan)); ok(await call(`import json; checks.check_scan(json.loads(SCAN))`)); } catch (e) { bad("scan", e); }

  const roles = defaultRoles(scan);
  const answers = (rate) => ({ project_name: "DỰ ÁN THỬ", revision_label: "R1 (14/12/2026)", rate_sheet: rate, roles, factors: {} });
  try {
    const r = makeCfg(scan, { ...answers(undefined) });
    if (r.cfg || !r.errors.some(e => e.includes("RATE"))) throw new Error("Phải chặn khi chưa trả lời câu RATE");
    ok("cfg: chặn dựng khung khi chưa chọn Có/Không sheet RATE");
    const r2 = makeCfg(scan, { ...answers(true), roles: { ...roles, "BILL 1": { role: "MEP", code: "E" } } });
    if (r2.cfg || !r2.errors.some(e => e.includes("BILL 1"))) throw new Error("Phải chặn sheet bố cục khác chuẩn");
    ok("cfg: chặn dựng khung sheet bố cục khác chuẩn (chỉ Đơn giá/Thành tiền)");
  } catch (e) { bad("cfg", e); }

  for (const rate of [true, false]) {
    const tag = rate ? "RATE" : "NORATE";
    console.log(`\n[2] Dựng khung – ${rate ? "CÓ" : "KHÔNG"} sheet RATE`);
    const { cfg, errors } = makeCfg(scan, answers(rate));
    if (!cfg) { bad("makeCfg", errors.join("; ")); continue; }
    let built;
    try {
      py.FS.writeFile("/work/input.xlsx", fixture);
      built = await buildFrame(py, cfg);
      const f = path.join(OUT, `khung_${tag}.xlsx`);
      await writeFile(f, built.bytes);
      ok(`dựng xong: ${built.report.total.items} dòng, ${built.report.total.coded} có mã, vùng làm việc từ cột ${built.report.workspace_start}`);
      if (built.report.workspace_start !== "N") throw new Error("Vùng làm việc phải bắt đầu ở cột N, đang là " + built.report.workspace_start);
      if (!built.report.log.cdt_notes || built.report.log.cdt_notes.length < 2) throw new Error("Ghi chú CĐT ngoài form phải lưu vào log cdt_notes");
      if (!built.report.log.warn.some(w => w.includes("lệch cột/dòng"))) throw new Error("Phải cảnh báo ô tổng hợp CĐT trỏ lệch cột");
      ok("log: cdt_notes + cảnh báo trỏ lệch cột");
      await toPy(f, `/work/k_${tag}.xlsx`);
      ok(await call(`checks.check_frame("/work/k_${tag}.xlsx", ${rate ? "True" : "False"})`));
      if (!rate) { console.log("\n[3b] Điền giá NCC từ báo giá (dien_ncc.py)"); ok(await call(`checks.check_ncc("/work/k_${tag}.xlsx")`)); }
      if (!rate) {
        console.log("\n[3c] Báo giá PDF (LibreOffice in PDF -> pdf.js tách dòng như add-in -> dien_ncc)");
        if (!SOFFICE) console.log("  - SKIP (không có LibreOffice)");
        else try {
          await call(`checks.make_pdf_quote("/work/bg_pdf.xlsx")`);
          const xf = path.join(OUT, "bg_pdf.xlsx");
          await toHost("/work/bg_pdf.xlsx", xf);
          execFileSync(SOFFICE, ["--headless", "--norestore", "--convert-to", "pdf", "--outdir", OUT, xf], { stdio: "ignore", timeout: 300000 });
          const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
          const { pdfLines } = await import("../addin/js/pdftext.mjs");
          const pages = await pdfLines(new Uint8Array(await readFile(path.join(OUT, "bg_pdf.pdf"))), pdfjs);
          py.globals.set("PAGES", JSON.stringify(pages));
          ok(await call(`checks.check_pdf(PAGES, "/work/k_${tag}.xlsx")`));
        } catch (e) { bad("PDF", e); }
        try {   // (16.12.2026) OCR PDF scan: ghép chữ OCR theo hàng bảng (mốc = cụm số), lượt OCR chữ số thay số đọc sai
          const { linesFromOcr, mergeOcr } = await import("../addin/js/pdftext.mjs");
          const W = (t, x0, y0, x1, y1) => ({ text: t, bbox: { x0, y0, x1, y1 } });
          const words = [W("1", 10, 100, 25, 130), W("Cáp", 60, 80, 120, 110), W("chống", 130, 80, 220, 110), W("cháy", 230, 80, 300, 110),
            W("Cu/Mica/LSZH", 60, 120, 260, 150), W("4x35mm?", 270, 120, 380, 150), W("m", 500, 100, 520, 130),
            W("L", 600, 100, 640, 130), W("523.301", 700, 100, 820, 130), W("30.351.458", 900, 100, 1060, 130),
            W("2", 10, 200, 25, 230), W("Cáp", 60, 200, 120, 230), W("Cu/PVC", 130, 200, 230, 230), W("16mm2", 240, 200, 330, 230),
            W("m", 500, 200, 520, 230), W("470", 600, 200, 650, 230), W("15.000", 700, 200, 800, 230), W("7.050.000", 900, 200, 1040, 230)];
          const nums = [{ text: "58", bbox: { x0: 600, y0: 101, x1: 640, y1: 129 }, confidence: 96 }];
          const L = linesFromOcr(mergeOcr(words, nums));
          const r1 = L.find((l) => l.includes("523.301")), r2 = L.find((l) => l.includes("15.000"));
          if (!r1 || !/Cáp chống cháy/.test(r1) || !/Cu\/Mica\/LSZH 4x35mm2/.test(r1) || !/ 58 523\.301 30\.351\.458$/.test(r1)) throw new Error("dòng 2 tầng: " + JSON.stringify(L));
          if (!/^2 Cáp Cu\/PVC 16mm2 m 470 15\.000 7\.050\.000$/.test(r2)) throw new Error("dòng thường: " + JSON.stringify(L));
          ok("OCR: ghép dòng bảng scan + lượt chữ số");
        } catch (e) { bad("OCR ghép dòng", e); }
      }
    } catch (e) { bad("dựng khung " + tag, e); continue; }

    if (!SOFFICE) { console.log("  - SKIP tính lại (không có LibreOffice)"); continue; }
    try {
      const rc = recalc(path.join(OUT, `khung_${tag}.xlsx`));
      await toPy(rc, `/work/k_${tag}_v.xlsx`);
      const errs = JSON.parse(await call(`import json; json.dumps(checks.errors_in("/work/k_${tag}_v.xlsx"))`));
      if (errs.length) throw new Error("Lỗi công thức mới: " + errs.slice(0, 10).join(", "));
      ok("tính lại bằng LibreOffice: không có #REF!/#NAME?/#VALUE!/#DIV/0!");
      // điền giá giả -> đối soát INDEX = 0
      await call(`checks.fill_prices("/work/k_${tag}.xlsx", "/work/p_${tag}.xlsx", ${rate ? "True" : "False"})`);
      await toHost(`/work/p_${tag}.xlsx`, path.join(OUT, `gia_${tag}.xlsx`));
      const rc2 = recalc(path.join(OUT, `gia_${tag}.xlsx`));
      await toPy(rc2, `/work/p_${tag}_v.xlsx`);
      if (rate) {
        ok(await call(`checks.check_reconcile("/work/p_${tag}_v.xlsx")`));
        ok(await call(`checks.check_plan_conflicts("/work/p_${tag}.xlsx", "/work/p_${tag}_v.xlsx")`));
      } else {
        console.log("\n[3] Điền giá – chọn giá (chon_gia.py)");
        ok(await call(`checks.check_plan("/work/p_${tag}.xlsx", "/work/p_${tag}_v.xlsx")`));
        await call(`checks.apply_plan("/work/p_${tag}.xlsx", "/work/p_${tag}_v.xlsx", "/work/c_${tag}.xlsx")`);
        await toHost(`/work/c_${tag}.xlsx`, path.join(OUT, `chongia_${tag}.xlsx`));
        const rc3 = recalc(path.join(OUT, `chongia_${tag}.xlsx`));
        await toPy(rc3, `/work/c_${tag}_v.xlsx`);
        const errs3 = JSON.parse(await call(`import json; json.dumps(checks.errors_in("/work/c_${tag}_v.xlsx"))`));
        if (errs3.length) throw new Error("Lỗi sau khi chọn giá: " + errs3.slice(0, 10).join(", "));
        ok(await call(`checks.check_after_choose("/work/c_${tag}_v.xlsx")`));
        ok(await call(`checks.check_reconcile("/work/c_${tag}_v.xlsx")`));
        console.log("\n[11] Gửi giá – hoàn thiện hồ sơ gửi CĐT (gui_gia.py)");
        try { ok(await call(`checks.check_gui("/work/c_${tag}_v.xlsx")`)); } catch (e) { bad("gửi giá", e); }
      }
    } catch (e) { bad("tính lại / giá " + tag, e); }
  }

  console.log("\n[4] Form CĐT tiếng Anh (KL chia khu, tiêu đề 2 hàng, TOTAL OF … EXCL. VAT)");
  try {
    await call(`make_fixture.main_en("/work/fixture_en.xlsx")`);
    const fx = py.FS.readFile("/work/fixture_en.xlsx");
    await writeFile(path.join(OUT, "fixture_en.xlsx"), fx);
    const scanEn = await scanWorkbook(py, fx);
    py.globals.set("SCAN_EN", JSON.stringify(scanEn));
    ok(await call(`import json; checks.check_scan_en(json.loads(SCAN_EN))`));
    const { cfg, errors } = makeCfg(scanEn, { project_name: "THỬ EN", revision_label: "R1", rate_sheet: true, roles: defaultRoles(scanEn), factors: {} });
    if (!cfg) throw new Error("makeCfg: " + errors.join("; "));
    py.FS.writeFile("/work/input.xlsx", fx);
    const built = await buildFrame(py, cfg);
    const f = path.join(OUT, "khung_EN.xlsx");
    await writeFile(f, built.bytes);
    await toPy(f, "/work/k_EN.xlsx");
    py.globals.set("WARN_EN", JSON.stringify(built.report.log.warn || []));
    ok(await call(`import json; checks.check_frame_en("/work/k_EN.xlsx", json.loads(WARN_EN))`));
    if (SOFFICE) {
      const rc = recalc(f);
      await toPy(rc, "/work/k_EN_v.xlsx");
      const errs = JSON.parse(await call(`import json; json.dumps(checks.errors_in("/work/k_EN_v.xlsx"))`));
      if (errs.length) throw new Error("Lỗi công thức: " + errs.slice(0, 10).join(", "));
      ok("form tiếng Anh: tính lại không lỗi công thức");
    }
  } catch (e) { bad("form tiếng Anh", e); }

  console.log("\n[5] Form gộp nhiều hệ MEP trong 1 sheet (KL nhà thầu có sẵn, Vận chuyển, song ngữ)");
  try {
    await call(`make_fixture.main_multi("/work/fixture_multi.xlsx")`);
    const fx = py.FS.readFile("/work/fixture_multi.xlsx");
    await writeFile(path.join(OUT, "fixture_multi.xlsx"), fx);
    const scanM = await scanWorkbook(py, fx);
    py.globals.set("SCAN_M", JSON.stringify(scanM));
    ok(await call(`import json; checks.check_scan_multi(json.loads(SCAN_M))`));
    const { cfg, errors } = makeCfg(scanM, { project_name: "THỬ MULTI", revision_label: "R1", rate_sheet: true, roles: defaultRoles(scanM), factors: {} });
    if (!cfg) throw new Error("makeCfg: " + errors.join("; "));
    py.FS.writeFile("/work/input.xlsx", fx);
    const built = await buildFrame(py, cfg);
    const f = path.join(OUT, "khung_MULTI.xlsx");
    await writeFile(f, built.bytes);
    await toPy(f, "/work/k_M.xlsx");
    py.globals.set("REP_M", JSON.stringify(built.report));
    ok(await call(`import json; checks.check_frame_multi("/work/k_M.xlsx", json.loads(REP_M))`));
    if (SOFFICE) {
      const rc = recalc(f);
      await toPy(rc, "/work/k_M_v.xlsx");
      const errs = JSON.parse(await call(`import json; json.dumps(checks.errors_in("/work/k_M_v.xlsx"))`));
      if (errs.length) throw new Error("Lỗi công thức: " + errs.slice(0, 10).join(", "));
      ok("form nhiều hệ: tính lại không lỗi công thức");
    }
  } catch (e) { bad("form nhiều hệ", e); }

  console.log("\n[7] Form Đơn giá & Thành tiền chia VT|NC|HAO HỤT|TỔNG (file xuất từ Google Sheets)");
  try {
    await call(`make_fixture.main_waste("/work/fixture_waste.xlsx")`);
    const fx = py.FS.readFile("/work/fixture_waste.xlsx");
    await writeFile(path.join(OUT, "fixture_waste.xlsx"), fx);
    const scanW = await scanWorkbook(py, fx);
    const { cfg, errors } = makeCfg(scanW, { project_name: "THỬ HAO HỤT", revision_label: "R1", rate_sheet: false, roles: defaultRoles(scanW), factors: {} });
    if (!cfg) throw new Error("makeCfg: " + errors.join("; "));
    py.FS.writeFile("/work/input.xlsx", fx);
    const built = await buildFrame(py, cfg);
    const f = path.join(OUT, "khung_WASTE.xlsx");
    await writeFile(f, built.bytes);
    await toPy(f, "/work/k_W.xlsx");
    ok(await call(`checks.check_frame_waste("/work/k_W.xlsx")`));
    if (SOFFICE) {
      const rc = recalc(f);
      await toPy(rc, "/work/k_W_v.xlsx");
      const errs = JSON.parse(await call(`import json; json.dumps(checks.errors_in("/work/k_W_v.xlsx"))`));
      if (errs.length) throw new Error("Lỗi công thức: " + errs.slice(0, 10).join(", "));
      ok("form hao hụt: tính lại không lỗi công thức (không vòng, không #NAME?)");
    }
  } catch (e) { bad("form hao hụt", e); }

  console.log("\n[8] Cột nhân công ghi \"NC + MTC\" (nhân công + máy thi công)");
  try {
    await call(`make_fixture.main_ncmtc("/work/fixture_ncmtc.xlsx")`);
    const fx = py.FS.readFile("/work/fixture_ncmtc.xlsx");
    const scanN = await scanWorkbook(py, fx);
    const s0 = scanN.sheets[0];
    if (!s0.frameable || s0.cols.lab !== "H") throw new Error(`không nhận cột NC + MTC: frameable=${s0.frameable} cols=${JSON.stringify(s0.cols)}`);
    const { cfg, errors } = makeCfg(scanN, { project_name: "THỬ NC MTC", revision_label: "R1", rate_sheet: false, roles: defaultRoles(scanN), factors: {} });
    if (!cfg) throw new Error("makeCfg: " + errors.join("; "));
    py.FS.writeFile("/work/input.xlsx", fx);
    const built = await buildFrame(py, cfg);
    const items = built.report.total.items;
    if (items !== 4) throw new Error("số dòng dựng khung = " + items + " (mong 4: kể cả mục 'V. Công tác khác', trừ mục lớn 'F')");
    ok("cột \"NC + MTC\" = nhân công; mục La Mã \"V\" thuộc PHẦN MEP; mục lớn \"F\" ngoài MEP – 4 dòng MEP");
    // trình bày (lỗi người dùng chụp 15.12.2026): tiêu đề gộp 3 hàng không bị cắt; cột WEC cùng định dạng tiêu đề; dòng ngoài MEP không trắng
    const fmt = await py.runPythonAsync(`
import openpyxl, json
ws = openpyxl.load_workbook("/work/output.xlsx").worksheets[0]
mg = {str(m) for m in ws.merged_cells.ranges}
fl = lambda a: (ws[a].fill.fgColor.rgb if ws[a].fill.fill_type else None)
rF = next(r for r in range(7, 30) if ws[f"A{r}"].value == "F")
rS = next(r for r in range(7, 40) if ws[f"B{r}"].value == "THÀNH TIỀN SAU THUẾ")
rT = next(r for r in range(7, 40) if ws[f"B{r}"].value == "TỔNG CỘNG TRƯỚC THUẾ")
extra = [c.coordinate for row in ws.iter_rows() for c in row if isinstance(c.value, str) and "TỔNG PHẦN MEP" in c.value]
ix = openpyxl.load_workbook("/work/output.xlsx")["INDEX"]
refs = [str(c.value) for row in ix.iter_rows() for c in row if isinstance(c.value, str) and ws.title in c.value]
json.dumps({"extra": extra, "refs": refs, "rT": rT, "M": ws[f"M{rT}"].value, "pa": ws.print_area, "rS": rS,"freeze": ws.freeze_panes,"G": "G3:G5" in mg, "N": "N3:N5" in mg, "N3b": bool(ws["N3"].font.b), "N3fill": fl("N3"),
            "F3fill": fl("F3"), "GF": fl(f"G{rF}"), "NF": fl(f"N{rF}"), "FF": fl(f"F{rF}")})`);
    const f = JSON.parse(fmt);
    if (+f.freeze.replace(/[A-Z]+/, "") < 6) throw new Error("freeze cắt đôi tiêu đề 3 hàng: " + f.freeze);
    if (!f.G || !f.N) throw new Error("cột KL WEC / Thành tiền WEC chưa gộp đủ 3 hàng tiêu đề: " + fmt);
    if (!f.N3b || f.N3fill !== f.F3fill) throw new Error("tiêu đề THÀNH TIỀN WEC không cùng định dạng tiêu đề: " + fmt);
    if (f.GF !== f.FF || f.NF !== f.FF) throw new Error("dòng mục lớn ngoài MEP: cột WEC bị trắng: " + fmt);
    // người dùng chốt 15.12.2026: không tạo ô "TỔNG PHẦN MEP" riêng – INDEX trỏ thẳng ô Thành tiền (M) / Thành tiền WEC (N) dòng tổng
    if (f.extra.length) throw new Error("không được tạo ô TỔNG PHẦN MEP riêng: " + f.extra.join(","));
    if (!f.refs.some((x) => x.endsWith(`!N${f.rT}`)) || !f.refs.some((x) => x.endsWith(`!M${f.rT}`))) throw new Error("INDEX phải trỏ N/M dòng tổng: " + f.refs.join(" | "));
    if (!String(f.M).startsWith("=SUBTOTAL(9,M")) throw new Error("ô tổng Thành tiền CĐT để trống phải được điền SUBTOTAL: " + f.M);
    if (+String(f.pa).match(/(\d+)$/)[1] < f.rS) throw new Error("vùng in cắt mất dòng THUẾ VAT / SAU THUẾ: " + f.pa + " (bảng tới dòng " + f.rS + ")");
    ok("trình bày: tiêu đề gộp 3 hàng nguyên vẹn, freeze dưới tiêu đề, cột WEC đúng định dạng dòng");
    ok("INDEX trỏ thẳng ô Thành tiền / Thành tiền WEC của dòng TỔNG CỘNG – không tạo ô TỔNG PHẦN MEP");
    // biến thể có sẵn dòng "Cộng phần MEP": INDEX trỏ vào đúng dòng đó (chọn ô linh hoạt theo form)
    await call(`make_fixture.main_ncmtc("/work/fixture_ncmtc2.xlsx", mep_sub=True)`);
    const fx2 = py.FS.readFile("/work/fixture_ncmtc2.xlsx");
    const sc2 = await scanWorkbook(py, fx2);
    const c2 = makeCfg(sc2, { project_name: "THỬ", revision_label: "R1", rate_sheet: false, roles: defaultRoles(sc2), factors: {} });
    py.FS.writeFile("/work/input.xlsx", fx2);
    await buildFrame(py, c2.cfg);
    const g = JSON.parse(await py.runPythonAsync(`
import openpyxl, json
wb = openpyxl.load_workbook("/work/output.xlsx"); ws = wb.worksheets[0]
rC = next(r for r in range(7, 40) if ws[f"B{r}"].value == "Cộng phần MEP")
refs = [str(c.value) for row in wb["INDEX"].iter_rows() for c in row if isinstance(c.value, str) and ws.title in c.value]
extra = [c.coordinate for row in ws.iter_rows() for c in row if isinstance(c.value, str) and "TỔNG PHẦN MEP" in c.value]
json.dumps({"rC": rC, "refs": refs, "extra": extra, "N": ws[f"N{rC}"].value})`));
    if (g.extra.length || !g.refs.some((x) => x.endsWith(`!N${g.rC}`)) || !g.refs.some((x) => x.endsWith(`!M${g.rC}`)))
      throw new Error("form có dòng 'Cộng phần MEP': INDEX phải trỏ N/M dòng đó: " + JSON.stringify(g));
    ok("form có sẵn dòng 'Cộng phần MEP' -> INDEX trỏ vào dòng đó (" + g.N + ")");
  } catch (e) { bad("NC + MTC", e); }

  console.log("\n[9] Tiêu đề cột lạ: suy theo công thức / vị trí, báo rõ cột thiếu, cho chọn cột tay");
  try {
    await call(`make_fixture.main_struct("/work/fixture_struct.xlsx")`);
    const fx = py.FS.readFile("/work/fixture_struct.xlsx");
    const sc = await scanWorkbook(py, fx);
    const by = Object.fromEntries(sc.sheets.map((s) => [s.sheet, s]));
    const want = { F1: { mat: "G", lab: "H", tot: "I", amt: "J" }, F2: { mat: "G", lab: "H", tot: "I" } };
    for (const [nm, w] of Object.entries(want))
      for (const [k, v] of Object.entries(w))
        if (by[nm].cols[k] !== v) throw new Error(`${nm}: cột ${k} = ${by[nm].cols[k]} (mong ${v}); cols=${JSON.stringify(by[nm].cols)}`);
    if (!by.F1.frameable || !(by.F1.guessed || []).includes("lab")) throw new Error("F1 phải dựng được và ghi nhận đã suy cột NC: " + JSON.stringify(by.F1));
    if (by.F3.frameable || !by.F3.missing.includes("lab") || !by.F3.missing.includes("tot")) throw new Error("F3 phải báo thiếu NC/Tổng: " + JSON.stringify(by.F3.missing));
    ok("suy cột theo công thức (F1) và vị trí (F2); F3 báo thiếu Nhân công, Tổng");
    // F3: người dùng tự gõ cột -> cấu hình hợp lệ, cột được ghi đè; chưa gõ -> lỗi nói rõ cột thiếu
    const { cfgmod } = { cfgmod: await import("../addin/js/cfg.mjs") };
    const base = { project_name: "X", rate_sheet: false, factors: {} };
    const e1 = cfgmod.makeCfg(sc, { ...base, roles: { F3: { role: "MEP", code: "P" } } });
    if (e1.cfg || !e1.errors.some((x) => x.includes("Đơn giá Nhân công") && x.includes("Đơn giá Tổng"))) throw new Error("lỗi F3 chưa nói rõ cột thiếu: " + e1.errors.join(" | "));
    const e2 = cfgmod.makeCfg(sc, { ...base, roles: { F3: { role: "MEP", code: "P", cols: { mat: "G", lab: "I", tot: "J", amt: "H" } } } });
    if (!e2.cfg || e2.cfg.layout.sheet_cols.F3.lab !== "I" || e2.cfg.layout.sheet_cols.F3.note !== "I") throw new Error("chọn cột tay không vào cfg: " + JSON.stringify(e2.errors.concat([e2.cfg && e2.cfg.layout.sheet_cols.F3])));
    const e3 = cfgmod.makeCfg(sc, { ...base, roles: {} });
    if (!e3.errors.some((x) => x.includes('Sheet "F3" thiếu cột'))) throw new Error("'Chưa có sheet MEP' phải chỉ ra sheet thiếu cột: " + e3.errors.join(" | "));
    ok("thông báo nói rõ cột thiếu; cột gõ tay được dùng khi dựng khung");
    // F1 dựng khung thật bằng cột suy ra
    const { cfg } = cfgmod.makeCfg(sc, { ...base, roles: { F1: { role: "MEP", code: "P" } } });
    py.FS.writeFile("/work/input.xlsx", fx);
    const built = await buildFrame(py, cfg);
    if (built.report.total.items !== 3) throw new Error("F1 dựng khung: " + built.report.total.items + " dòng (mong 3)");
    ok("sheet có tiêu đề lạ vẫn dựng khung được (3 dòng)");
    // F4: dòng quy cách con lấy mã dòng cha (người dùng duyệt 15.12.2026)
    const c4 = cfgmod.makeCfg(sc, { ...base, roles: { F4: { role: "MEP", code: "P" } } });
    if (!c4.cfg) throw new Error("F4 không dựng được: " + c4.errors.join(" | "));
    py.FS.writeFile("/work/input.xlsx", fx);
    const b4 = await buildFrame(py, c4.cfg);
    const res4 = await call(`
import openpyxl, json
from autocode import suggest
ws = openpyxl.load_workbook("/work/output.xlsx")["F4"]
cc = next(c for r in range(1, 12) for c in range(1, ws.max_column + 1) if str(ws.cell(r, c).value or "").strip().upper().startswith("CODE1"))
got = {str(ws.cell(r, 2).value): ws.cell(r, cc).value for r in range(6, 60) if ws.cell(r, 5).value}
json.dumps({"got": got, "valve": suggest("P", "Flanged gate valve Van cổng mặt bích", []), "ppr": got.get("Ống nước PPR D25 PN10")})`);
    const r4 = JSON.parse(res4), g = r4.got;
    if (!r4.valve || g.DN50 !== r4.valve || g.DN65 !== r4.valve) throw new Error("DN50/DN65 phải lấy mã tiêu đề cha " + r4.valve + ": " + JSON.stringify(g));
    if (!r4.ppr || g.D32 !== r4.ppr) throw new Error("D32 phải lấy mã dòng ống PPR phía trên: " + JSON.stringify(g));
    if (g["500x300"] !== "AIRG") throw new Error("miệng gió trong sheet cấp thoát nước vẫn phải theo hệ của tiêu đề (AIRG): " + JSON.stringify(g));
    // 16.12.2026: người dùng chốt mã mới – Flanged socket MJ = FSMJ (không phải ổ cắm SSSO), Odor control cap = OCC (không phải cáp)
    if (g.DN110 !== "FSMJ") throw new Error("'Flanged socket MJ' phải là FSMJ (không phải SSSO): " + g.DN110);
    if (g["0.95mm thickness"] !== "DUCT") throw new Error("'0.95mm thickness' sau dòng quy cách không ĐVT vẫn phải theo tiêu đề ống gió (DUCT): " + g["0.95mm thickness"]);
    if (g["0.58mm thickness"] !== "DUCT") throw new Error("ống gió 'bao gồm giá đỡ, vật tư phụ' phải là DUCT (không phải vật tư phụ): " + JSON.stringify(g));
    // tiêu đề cha đáng tin (louver) -> theo tiêu đề kể cả khi ngữ cảnh xa hơn (van) đã cho mã khác (người dùng duyệt 16.12.2026)
    if (g["800x400"] !== "LOUV") throw new Error("dòng quy cách dưới louver phải là LOUV: " + g["800x400"]);
    if (g["16A"]) throw new Error("tiêu đề 'ổ cắm' trong sheet cấp thoát nước ra mã khác hệ (" + g["16A"] + ") – phải để trống cho người dùng chọn");
    if (g.DN100 !== "OCC") throw new Error("'Odor control cap' (chụp khử mùi) phải là OCC (không phải cáp): " + g.DN100);
    ok(`dòng quy cách con lấy mã dòng cha (DN50/DN65 -> ${r4.valve}, D32 -> ${r4.ppr}, miệng gió -> AIRG; mã khác hệ để trống)`);
  } catch (e) { bad("suy cột theo cấu trúc", e); }

  console.log("\n[6] Luật gán mã theo khung làm giá chính thức (MIS VER 01)");
  try {
    ok(await call(`checks.check_autocode_ver01()`));
  } catch (e) { bad("gán mã VER 01", e); }

  console.log("\n[10] Giao diện add-in – chống lỗi ngầm (15.12.2026)");
  try {
    const wk = await readFile(path.join(ROOT, "addin/js/worker.mjs"), "utf8");
    const code = wk.split("\n").filter((l) => !l.trim().startsWith("//")).join("\n");
    const iOn = code.indexOf("self.onmessage"), iImp = code.indexOf("await import(");
    if (iOn < 0 || iImp < 0 || iOn > iImp) throw new Error("worker phải nhận lệnh (self.onmessage) TRƯỚC khi await import – không thì lệnh init gửi sớm bị rơi, 4 phút sau worker bị tắt giữa lúc dựng khung");
    if (!/early\.splice\(0\)\.forEach/.test(wk)) throw new Error("worker phải xử lý lại các lệnh đến sớm");
    ok("worker nhận lệnh ngay từ đầu, không rơi lệnh khởi động");
    const app = await readFile(path.join(ROOT, "addin/js/app.mjs"), "utf8");
    const lb = app.slice(app.indexOf("async function loadBoq"), app.indexOf("$(\"k-useopen\").onclick"));
    if (lb.indexOf("S.bytes = bytes") < lb.indexOf('py("scan"')) throw new Error("loadBoq phải quét xong mới nhận file (file hỏng không được thay file đang làm)");
    if (!/k-step2.*classList\.add\("hidden"\)/s.test(lb.slice(0, lb.indexOf("S.bytes = bytes")))) throw new Error("quét lỗi phải ẩn bước 2–4");
    if (!/function friendly\(/.test(app) || !/BadZipFile/.test(app)) throw new Error("lỗi Python phải được dịch ra lời dễ hiểu (không hiện traceback)");
    if (!/cmd === "init" && waiting\.size/.test(app)) throw new Error("init quá hạn không được tắt worker đang dựng khung");
    if (!/lockIn\(true\)/.test(app)) throw new Error("đang dựng khung phải khóa nút chọn file");
    ok("file hỏng: báo lời dễ hiểu, không giữ trạng thái file cũ; khóa chọn file khi đang dựng");
    // (16.12.2026) mọi id giao diện mà app.mjs dùng phải có trong taskpane.html; lệnh "ncc" (điền giá NCC) có ở worker + giới hạn thời gian
    const html = await readFile(path.join(ROOT, "addin/taskpane.html"), "utf8");
    const ids = [...new Set([...app.matchAll(/\$\("([a-z0-9-]+)"\)/g)].map((m) => m[1]))];
    const miss = ids.filter((id) => !html.includes(`id="${id}"`) && !app.includes(`id="${id}"`));   // id tạo động trong app.mjs cũng được
    if (miss.length) throw new Error("app.mjs dùng id không có trong taskpane.html: " + miss.join(", "));
    if (!/cmd === "ncc"/.test(wk) || !/ncc: \d+/.test(app)) throw new Error("thiếu lệnh ncc ở worker hoặc LIMIT");
    if (!/cmd === "handoff"/.test(wk) || !/handoff: \d+/.test(app)) throw new Error("thiếu lệnh handoff (Chuyển cho Claude) ở worker hoặc LIMIT");
    // (17.12.2026) Chuyển cho Claude: tự chép câu lệnh, báo thật khi bị chặn; câu lệnh thu gọn trong <details> (không giống ô chat)
    const ho = app.slice(app.indexOf('$("n-handoff").onclick'), app.indexOf('$("n-clean").onclick'));
    if (!/await copyText\(H\.prompt\)/.test(ho)) throw new Error("Chuyển cho Claude phải tự chép câu lệnh");
    if (!/function copyText[\s\S]*?return ok;/.test(ho) || !/Excel chặn tự chép/.test(ho)) throw new Error("chép thất bại phải trả false và báo người dùng");
    if (!/<details class="prompt-box">[\s\S]*?id="n-prompt"[\s\S]*?<\/details>/.test(html)) throw new Error("ô câu lệnh phải thu gọn trong <details>");
    if (!/KHÔNG phải ô chat/.test(html)) throw new Error("thiếu lời giải thích ô câu lệnh không phải ô chat");
    // (17.12.2026) bấm là sang thẳng Claude: chép cả báo giá vào sheet, không còn bước "kéo file báo giá"
    // (18.12.2026, người dùng chốt) KHÔNG tự tạo sheet trong BOQ của CĐT – việc + báo giá nằm trong câu lệnh
    if (/worksheets\.add\(/.test(ho)) throw new Error("Chuyển cho Claude không được tạo sheet trong BOQ CĐT");
    if (/worksheets\.add\(/.test(app.replace(/\/\/[^\n]*/g, ""))) throw new Error("add-in không được tự thêm sheet bằng Office.js (khung INDEX/RATE do Python dựng)");
    if (!/H\.quote_count/.test(ho)) throw new Error("Chuyển cho Claude phải báo số hạng mục báo giá trong câu lệnh");
    if (!/không cần kéo file báo giá/.test(html) || !/không thêm sheet nào/.test(html)) throw new Error("hướng dẫn phải nói không thêm sheet, không cần kéo file báo giá");
    // (17.12.2026) Tạo khung + Gửi giá chỉ dùng FILE ĐANG MỞ, nút đầu là nút mũi tên #002 (magbtn.mjs)
    for (const tab of ["tab-khung", "tab-gui"]) {
      const sec = html.slice(html.indexOf(`id="${tab}"`), html.indexOf("</main>", html.indexOf(`id="${tab}"`)));
      if (/type="file"/.test(sec)) throw new Error(tab + ": không còn ô chọn file – chỉ dùng file đang mở");
      if (!/class="u002"/.test(sec)) throw new Error(tab + ": thiếu nút #002");
    }
    if (!/initMagButtons\(\)/.test(app)) throw new Error("chưa gắn chuyển động nút #002");
    // (17.12.2026) nút hiện thô trong Excel: kiểu dáng nút phải ở style.css, nạp chuyển động lỗi không được làm hỏng add-in
    const css = await readFile(path.join(ROOT, "addin/css/style.css"), "utf8");
    if (!/\.u002-btn\{/.test(css) || !/\.u002-fill\{/.test(css)) throw new Error("CSS nút #002 phải nằm trong style.css");
    // (17.12.2026) chống nhấp nháy nút thô lúc mở pane: HTML ẩn .u002 trước, style.css (bản mới) mới hiện lại
    if (!/<style>\.u002\{display:none\}<\/style>[\s\S]*id="css0"/.test(html) || !/\.u002\{[^}]*display:grid/.test(css)) throw new Error("thiếu chống nhấp nháy nút #002");
    if (!/import\("\.\/magbtn\.mjs" \+ QV\)\.then\([\s\S]{0,80}\.catch\(/.test(app)) throw new Error("nạp magbtn.mjs phải có .catch (không chặn add-in)");
    // (17.12.2026) giao diện kiểu Apple: ui.mjs nạp không chặn; dải file; thanh bước; Nâng cao giữ ô Hãng ở ngoài; giao diện tối
    if (!/import\("\.\/ui\.mjs" \+ QV\)\.then\([\s\S]{0,80}\.catch\(/.test(app)) throw new Error("nạp ui.mjs phải có .catch");
    if (!/id="filebar"/.test(html) || !/id="k-stepper"/.test(html)) throw new Error("thiếu dải file / thanh bước");
    const adv = (html.match(/<details[^>]*id="n-adv"[\s\S]*?<\/details>/) || [""])[0];
    for (const id of ["n-disc", "n-rate", "n-mult", "n-suffix", "n-upd", "n-ncap"]) if (!adv.includes(`id="${id}"`)) throw new Error("Nâng cao thiếu " + id);
    if (adv.includes(`id="n-brand"`) || adv.includes(`id="n-ncc"`) || adv.includes(`id="n-fee"`)) throw new Error("Hãng/NCC/Phụ phí phải ở ngoài Nâng cao (người dùng chốt)");
    if (!/html\[data-theme="dark"\]\s*\{[^}]*--card/.test(css)) throw new Error("thiếu bộ màu giao diện tối");
    if (/[;{]\s*background:\s*#fff;/.test(css.split("/* Nút mũi tên")[0])) throw new Error("CSS nền còn mã màu trắng cứng – dùng biến để có giao diện tối");
    if (/Chọn file BOQ/.test(app)) throw new Error("còn lời nhắc dùng \"Chọn file BOQ\" đã bỏ");
    // (19.12.2026) hiệu ứng chuyển động: fx.mjs nạp không chặn; tôn trọng giảm chuyển động; KPI đếm lên trả đúng chữ gốc
    if (!/import\("\.\/fx\.mjs" \+ QV\)\.then\([\s\S]{0,80}\.catch\(/.test(app)) throw new Error("nạp fx.mjs phải có .catch");
    if (!/prefers-reduced-motion: reduce\) \{\s*\*, \*::before/.test(css)) throw new Error("thiếu tắt hiệu ứng khi giảm chuyển động");
    const fx = await readFile(path.join(ROOT, "addin/js/fx.mjs"), "utf8");
    if (!/k < 1 \? fmt\(cur\) : txt/.test(fx)) throw new Error("KPI đếm lên phải trả lại đúng chữ gốc");
    ok(`giao diện khớp mã (${ids.length} id), lệnh Điền giá NCC đã nối, Chuyển cho Claude tự chép câu lệnh`);
  } catch (e) { bad("giao diện add-in", e); }

  console.log(`\nKẾT QUẢ: ${passed} đạt, ${failed} lỗi`);
  process.exit(failed ? 1 : 0);
}
main().catch(e => { console.error(e); process.exit(2); });
