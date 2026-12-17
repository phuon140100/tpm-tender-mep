// Web Worker: chạy Python (Pyodide) tách khỏi giao diện để Excel không bị treo khi dựng khung file lớn.
// Nhận lệnh NGAY từ đầu (lỗi ngầm 15.12.2026): trước đây gán onmessage sau `await import(...)` -> lệnh "init" gửi lúc
// mở pane bị rơi khi mạng chậm; 4 phút sau giao diện tưởng treo, tắt worker và làm hỏng lần dựng khung đang chạy.
const early = [];
self.onmessage = (ev) => { early.push(ev); };
const { boot, scanWorkbook, buildFrame, planPrices, planNcc, nccHandoff, nccMeta, codeList, guiCheck, guiFinal, PYODIDE_CDN } = await import("./pyrt.mjs" + new URL(import.meta.url).search);

const ROOT = new URL("../../", import.meta.url);           // gốc repo trên GitHub Pages
let ready = null;

function log(msg) { self.postMessage({ type: "log", msg }); }

async function readFile(p) {
  // no-cache: luôn hỏi lại máy chủ -> nhận ngay bản mã mới nhất sau khi cập nhật skill trên GitHub
  const r = await fetch(new URL(p, ROOT), { cache: "no-cache" });
  if (!r.ok) throw new Error(`Không tải được ${p} (HTTP ${r.status})`);
  return new Uint8Array(await r.arrayBuffer());
}

function start() {
  if (!ready) ready = (async () => {
    log("Đang khởi động bộ chạy Python (tải thư viện – lần đầu có thể mất 1–2 phút)…");
    const { loadPyodide } = await import(PYODIDE_CDN + "pyodide.mjs");
    return boot(loadPyodide, readFile, { indexURL: PYODIDE_CDN, log });
  })();
  ready.catch(() => { ready = null; });          // lỗi mạng lúc khởi động: lần sau thử lại
  return ready;
}

// lỗi không bắt được trong worker -> báo về giao diện thay vì im lặng (giao diện còn có giới hạn thời gian)
self.addEventListener("unhandledrejection", (e) => log("Lỗi bộ chạy Python: " + String(e.reason && e.reason.message || e.reason)));

self.onmessage = async (ev) => {
  const { id, cmd, args } = ev.data || {};
  try {
    const { py, info } = await start();
    let result, transfer = [];
    if (cmd === "init") result = info;
    else if (cmd === "scan") {
      log(`Đang quét file (${(args.bytes.length / 1048576).toFixed(1)} MB – phân loại sheet, nhận cột)…`);
      result = await scanWorkbook(py, args.bytes);
    } else if (cmd === "build") {
      log(`Đang dựng khung (${(args.bytes.length / 1048576).toFixed(1)} MB)…`);
      py.FS.writeFile("/work/input.xlsx", args.bytes);
      const r = await buildFrame(py, args.cfg);
      result = { report: r.report, bytes: r.bytes };
      transfer = [r.bytes.buffer];
    } else if (cmd === "plan") result = await planPrices(py, args);
    else if (cmd === "ncc") {
      log("Đang đọc báo giá và khớp hạng mục…");
      if (args.bytes) py.FS.writeFile("/work/quote.xlsx", args.bytes);
      result = await planNcc(py, args);
    }
    else if (cmd === "meta") {
      if (args.bytes) py.FS.writeFile("/work/quote.xlsx", args.bytes);
      result = await nccMeta(py, args);
    }
    else if (cmd === "handoff") result = await nccHandoff(py, args);
    else if (cmd === "codes") result = await codeList(py);
    else if (cmd === "gui_check") {
      log("Đang kiểm tra hệ số, công thức, màu nền, vùng in…");
      py.FS.writeFile("/work/gui.xlsx", args.bytes);
      result = await guiCheck(py, args);
    } else if (cmd === "gui_final") {
      log("Đang tạo file gửi (số chết, xóa ngoài vùng in, làm sạch màu)…");
      if (args.bytes) py.FS.writeFile("/work/gui.xlsx", args.bytes);
      const r = await guiFinal(py, args);
      result = r; transfer = [r.bytes.buffer];
    }
    else throw new Error("Lệnh không hợp lệ: " + cmd);
    self.postMessage({ type: "done", id, ok: true, result }, transfer);
  } catch (e) {
    self.postMessage({ type: "done", id, ok: false, error: String(e && e.message || e) });
  }
};
early.splice(0).forEach((ev) => self.onmessage(ev));   // lệnh đến trước khi nạp xong mã
