// Khởi động Python (Pyodide) + nạp ĐÚNG các file .py của skill (single source of truth).
// Dùng chung cho: Web Worker của add-in (trình duyệt) và bộ kiểm thử tests/run.mjs (Node).
export const PYODIDE_VERSION = "314.0.8";
export const PYODIDE_CDN = `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`;

// Đường dẫn tính từ GỐC repo (GitHub Pages phục vụ nguyên repo).
export const WHEELS = [
  "addin/vendor/et_xmlfile-2.0.0-py3-none-any.whl",
  "addin/vendor/openpyxl-3.1.5-py2.py3-none-any.whl",
];
export const SCRIPTS = {
  "/tpm/khung": ["autocode.py", "codelib.py", "inventory.py", "build_pricing.py"].map(f => `plugins/khung-boq/skills/khung-boq/scripts/${f}`),
  "/tpm/diengia": ["chon_gia.py", "dien_ncc.py", "gui_gia.py"].map(f => `plugins/dien-gia/skills/dien-gia/scripts/${f}`),
};

/**
 * @param {Function} loadPyodide  hàm loadPyodide của Pyodide
 * @param {(path:string)=>Promise<Uint8Array>} readFile  đọc file theo đường dẫn từ gốc repo
 * @param {object} [opts]  {indexURL, log}
 */
export async function boot(loadPyodide, readFile, opts = {}) {
  const log = opts.log || (() => {});
  log("Đang khởi động Python…");
  const py = await loadPyodide(opts.indexURL ? { indexURL: opts.indexURL } : {});
  log("Đang nạp openpyxl + Pillow…");
  // Pillow: để openpyxl ĐỌC và GIỮ hình ảnh trong file CĐT (logo…) – thiếu Pillow thì hình bị bỏ khi lưu (lỗi 15.12.2026)
  await py.loadPackage("pillow", { messageCallback: () => {} });
  for (const w of WHEELS) {
    const buf = await readFile(w);
    py.unpackArchive(buf, "wheel");
  }
  log("Đang nạp mã nguồn skill…");
  for (const [dir, files] of Object.entries(SCRIPTS)) {
    py.FS.mkdirTree(dir);
    for (const f of files) {
      const buf = await readFile(f);
      py.FS.writeFile(`${dir}/${f.split("/").pop()}`, buf);
    }
  }
  py.FS.mkdirTree("/work");
  await py.runPythonAsync(`
import sys, importlib
for d in ("/tpm/khung", "/tpm/diengia"):
    if d not in sys.path:
        sys.path.insert(0, d)
import openpyxl, autocode, codelib, inventory, build_pricing, chon_gia, dien_ncc, gui_gia
TPM_INFO = {"openpyxl": openpyxl.__version__, "codes": len(codelib.LIB), "chon_gia": chon_gia.VERSION}
`);
  const info = py.globals.get("TPM_INFO").toJs({ dict_converter: Object.fromEntries });
  log(`Python sẵn sàng (openpyxl ${info.openpyxl}, ${info.codes} mã INDEX).`);
  return { py, info };
}

// ---- các lệnh gọi sang Python (trả JSON thuần) ----
export async function scanWorkbook(py, bytes) {
  py.FS.writeFile("/work/input.xlsx", bytes);
  const r = await py.runPythonAsync(`import json, inventory\njson.dumps(inventory.scan("/work/input.xlsx"), ensure_ascii=False, default=str)`);
  return JSON.parse(r);
}

export async function buildFrame(py, cfg) {
  const c = Object.assign({}, cfg, { input: "/work/input.xlsx", output: "/work/output.xlsx" });
  py.globals.set("CFG_JSON", JSON.stringify(c));
  const r = await py.runPythonAsync(`
import json, importlib, build_pricing, autocode, codelib
importlib.reload(codelib); importlib.reload(autocode); importlib.reload(build_pricing)   # trạng thái sạch mỗi lần dựng
json.dumps(build_pricing.main(json.loads(CFG_JSON)), ensure_ascii=False, default=str)`);
  return { report: JSON.parse(r), bytes: py.FS.readFile("/work/output.xlsx") };
}

export async function planPrices(py, payload) {
  py.globals.set("PLAN_JSON", JSON.stringify(payload));
  const r = await py.runPythonAsync(`import chon_gia\nchon_gia.plan_snapshot_json(PLAN_JSON)`);
  return JSON.parse(r);
}

export async function codeList(py) {
  const r = await py.runPythonAsync(`
import json, codelib
_o, _g = [], ""
for _it in codelib.LIB:
    if _it[0] == "G":
        _g = _it[2]
    else:
        _o.append({"code": _it[1], "desc": _it[2], "sys": _it[3], "factor": _it[5], "group": _g})
json.dumps(_o, ensure_ascii=False)`);
  return JSON.parse(r);
}

// Điền giá NCC từ báo giá (dien_ncc.py): báo giá Excel đã ghi ở /work/quote.xlsx, hoặc PDF đã tách dòng (args.pdf_pages)
export async function planNcc(py, args) {
  py.globals.set("NCC_JSON", JSON.stringify({ sheets: args.sheets, quote: args.pdf_pages ? null : "/work/quote.xlsx", pdf_pages: args.pdf_pages || null,
    ncc: args.ncc, date: args.date, opts: args.opts || {} }));
  const r = await py.runPythonAsync(`import dien_ncc\ndien_ncc.plan_json(NCC_JSON)`);
  return JSON.parse(r);
}

// Đọc Tên NCC / Ngày / Hãng từ báo giá (dien_ncc.meta_json) – tự điền khi chọn file
export async function nccMeta(py, args) {
  py.globals.set("META_JSON", JSON.stringify({ quote: args.pdf_pages ? null : "/work/quote.xlsx", pdf_pages: args.pdf_pages || null, name: args.name || "" }));
  return JSON.parse(await py.runPythonAsync(`import dien_ncc\ndien_ncc.meta_json(META_JSON)`));
}

// Phần còn lại cho Claude for Excel (dien_ncc.handoff): bảng + câu lệnh dán sẵn
export async function nccHandoff(py, args) {
  py.globals.set("HANDOFF_JSON", JSON.stringify(args));
  const r = await py.runPythonAsync(`import dien_ncc\ndien_ncc.handoff_json(HANDOFF_JSON)`);
  return JSON.parse(r);
}

// Gửi giá (gui_gia.py): kiểm tra file làm giá / tạo file gửi CĐT (file ở /work/gui.xlsx)
export async function guiCheck(py, args) {
  py.globals.set("GUI_JSON", JSON.stringify({ path: "/work/gui.xlsx", name: args.name || "" }));
  return JSON.parse(await py.runPythonAsync(`import gui_gia\ngui_gia.check_json(GUI_JSON)`));
}
export async function guiFinal(py, args) {
  py.globals.set("GUI_JSON", JSON.stringify({ path: "/work/gui.xlsx", out: "/work/gui_out.xlsx", name: args.name || "", opts: args.opts || {} }));
  const report = JSON.parse(await py.runPythonAsync(`import gui_gia\ngui_gia.finalize_json(GUI_JSON)`));
  return { report, bytes: py.FS.readFile("/work/gui_out.xlsx") };
}
