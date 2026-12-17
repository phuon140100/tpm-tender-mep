// Giao diện add-in TPM Tender MEP. Logic nghiệp vụ KHÔNG nằm ở đây: mọi quy tắc nằm trong file .py của skill
// (khung-boq: build_pricing.py…, điền-giá: chon_gia.py) chạy qua worker.mjs. File này chỉ hỏi – hiển thị – đọc/ghi Excel.
// ?v=<VERSION> truyền xuống mọi module con (cfg, worker, pyrt) để không dùng bản cũ trong bộ nhớ đệm
const QV = new URL(import.meta.url).search;
const { SYSTEMS, FACTOR_LABELS, DELETE_HINT, fold, defaultRoles, makeCfg, outputName, FRAME_KEYS, COL_LABELS, effectiveCols, missingCols, isFrameable } = await import("./cfg.mjs" + QV);

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const S = { scan: null, bytes: null, fileName: "", roles: {}, result: null, plan: null, undo: null, inExcel: false };

// ---------------------------------------------------------------- trạng thái / worker
// Thông báo NỔI ở đáy pane (không che tiêu đề/tab – lỗi 15.12.2026): đang chạy -> giữ tới khi xong;
// xong/thông tin -> tự ẩn sau vài giây; lỗi -> giữ tới khi bấm vào để tắt.
let statusTimer = null, TH = null;
const { createThinking } = await import("./thinking.mjs" + QV);
const { createDropzone } = await import("./dropzone.mjs" + QV);
function status(msg, kind = "") {
  const el = $("status");
  clearTimeout(statusTimer);
  if (!msg) return el.classList.add("hidden");
  // đang chạy: các bước hiện thành dòng "đang làm" (chữ có vệt sáng, sao xoay; bấm xem các bước); xong -> gập lại "… · Ns"
  if (kind === "busy" || (TH && TH.running)) {
    if (!TH || !el.contains(TH.el)) { el.textContent = ""; TH = createThinking(el); }
    el.className = "status thinking " + kind;
    if (kind === "busy") return TH.step(msg);
    TH.finish(msg, kind);
    // xong (trừ lỗi): giữ 1 giây rồi ẩn (người dùng chốt 17.12.2026); đang mở xem các bước thì chờ gập lại mới ẩn
    const hide = () => TH.el.querySelector("[aria-expanded=true]") ? (statusTimer = setTimeout(hide, 1000)) : el.classList.add("hidden");
    if (kind !== "bad") statusTimer = setTimeout(hide, 1000);
    return;
  }
  TH = null;
  el.className = "status " + kind;
  el.innerHTML = (kind === "busy" ? '<span class="spin"></span>' : "") + esc(msg) + (kind === "bad" ? ' <span class="x">✕</span>' : "");
  if (kind !== "busy" && kind !== "bad") statusTimer = setTimeout(() => el.classList.add("hidden"), Math.min(9000, 4000 + msg.length * 30));
}
// nút (i) cạnh tiêu đề thẻ: bật/tắt phần chú thích của thẻ đó (mặc định ẩn – giao diện ít chữ)
document.addEventListener("click", (e) => {
  const b = e.target.closest && e.target.closest(".help-btn");
  if (b) { e.preventDefault(); b.closest(".card").classList.toggle("show-help"); }
});
document.getElementById("status").onclick = (e) => { const c = document.getElementById("status").className; if (!c.includes("busy") && (!c.includes("thinking") || e.target.closest(".x"))) status(""); };
// Bộ chạy Python (worker). Chốt 15.12.2026 (lỗi "bấm tạo khung cứ xoay hoài"): trước đây worker sập/treo thì lời gọi
// không bao giờ kết thúc. Nay: bắt lỗi worker, giới hạn thời gian từng lệnh, quá hạn -> dừng & tạo worker mới + báo rõ bước.
const LIMIT = { meta: 300, init: 240, scan: 300, build: 1200, plan: 900, ncc: 900, handoff: 120, codes: 240, gui_check: 300, gui_final: 600 };   // giây
let worker = null, seq = 0, stage = "";
const waiting = new Map();
function failAll(msg) {
  for (const [, w] of waiting) { clearTimeout(w.t); w.rej(new Error(msg)); }
  waiting.clear();
}
function resetWorker(msg) {
  try { worker && worker.terminate(); } catch (e) { /* bỏ qua */ }
  worker = null;
  failAll(msg);
}
function getWorker() {
  if (worker) return worker;
  worker = new Worker(new URL("./worker.mjs" + QV, import.meta.url), { type: "module" });
  worker.onmessage = (ev) => {
    const m = ev.data;
    if (m.type === "log") { stage = m.msg; return status(m.msg, "busy"); }
    const w = waiting.get(m.id);
    if (!w) return;
    waiting.delete(m.id);
    clearTimeout(w.t);
    m.ok ? w.res(m.result) : w.rej(new Error(m.error));
  };
  worker.onerror = (e) => { e.preventDefault && e.preventDefault(); resetWorker("Bộ chạy Python bị lỗi" + (e.message ? ": " + e.message : "") + " – đã khởi động lại, bấm lại thao tác vừa rồi."); };
  worker.onmessageerror = () => resetWorker("Bộ chạy Python không nhận được dữ liệu – đã khởi động lại, bấm lại thao tác vừa rồi.");
  return worker;
}
function py(cmd, args, transfer = []) {
  return new Promise((res, rej) => {
    const id = ++seq, sec = LIMIT[cmd] || 600;
    stage = "";
    const t = setTimeout(() => {
      waiting.delete(id);
      // lệnh "init" quá hạn KHÔNG được tắt worker khi đang có việc khác (quét/dựng) – nếu không sẽ làm hỏng việc đó
      if (cmd === "init" && waiting.size) return rej(new Error("khởi động chậm (vẫn đang xử lý việc khác)"));
      rej(new Error(`Quá ${Math.round(sec / 60)} phút không phản hồi${stage ? " (đang ở bước: " + stage + ")" : ""}. Đã khởi động lại bộ chạy Python – `
        + "bấm lại; nếu vẫn kẹt: đóng/mở lại pane, kiểm tra mạng, hoặc dùng \"Chọn file BOQ…\" (chọn file đã lưu trên máy)."));
      resetWorker("Đã khởi động lại bộ chạy Python.");
    }, sec * 1000);
    waiting.set(id, { res, rej, t });
    getWorker().postMessage({ id, cmd, args }, transfer);
  });
}
// Office add-in chặn alert/confirm -> hộp xác nhận tự vẽ
function ask(msg, yes = "Đồng ý", no = "Hủy") {
  return new Promise((res) => {
    $("modal-msg").textContent = msg;
    $("modal-yes").textContent = yes;
    $("modal-no").textContent = no;
    $("modal-no").classList.toggle("hidden", !no);
    $("modal").classList.remove("hidden");
    const done = (v) => { $("modal").classList.add("hidden"); $("modal-yes").onclick = $("modal-no").onclick = null; res(v); };
    $("modal-yes").onclick = () => done(true);
    $("modal-no").onclick = () => done(false);
  });
}
// Lỗi Python trả về cả traceback dài -> chỉ hiện câu cuối, dịch lỗi hay gặp sang lời dễ hiểu (traceback đủ vẫn ở console)
function friendly(e) {
  const raw = String((e && e.message) || e || "");
  if (!/Traceback \(most recent call last\)/.test(raw)) return raw;
  const last = raw.trim().split(/\n/).filter((l) => l.trim()).pop() || raw;
  if (/BadZipFile|not a zip file|InvalidFileException/.test(last))
    return "File không đọc được: không phải file .xlsx hợp lệ (file .xls cũ, file đang khóa mật khẩu hoặc file hỏng). Mở file trong Excel, Lưu thành .xlsx rồi chọn lại.";
  if (/MemoryError/.test(last)) return "File quá nặng, hết bộ nhớ khi xử lý – đóng bớt file/ứng dụng khác rồi thử lại.";
  if (/KeyError|IndexError|TypeError|ValueError|AttributeError/.test(last))
    return "Add-in gặp dạng dữ liệu chưa xử lý được (" + last.replace(/^\w+Error:\s*/, "").slice(0, 120) + "). Gửi file cho người phụ trách add-in để kiểm tra.";
  return last.slice(0, 300);
}
async function guard(label, fn) {
  try { status(label, "busy"); await fn(); if (TH && TH.running) status("Xong", "ok"); }
  catch (e) { console.error(e); status("Lỗi: " + friendly(e), "bad"); }
}

// ---------------------------------------------------------------- tabs, phiên bản
document.querySelectorAll(".tab").forEach((b) => b.onclick = () => {
  document.querySelectorAll(".tab").forEach((x) => x.classList.toggle("active", x === b));
  document.querySelectorAll(".pane").forEach((p) => p.classList.toggle("hidden", p.id !== "tab-" + b.dataset.tab));
});
fetch(new URL("../../VERSION", import.meta.url), { cache: "no-cache" }).then((r) => r.ok ? r.text() : "").then((v) => {
  $("ver").textContent = v.trim() ? "v" + v.trim() : "";
  $("about").innerHTML = `Phiên bản ${esc(v.trim())}. Add-in chạy chính các file Python của skill <b>khung-boq</b> và <b>điền-giá</b> (nguồn: repo GitHub), nên mỗi lần skill được cập nhật lên GitHub thì add-in tự dùng bản mới khi mở lại. Không cần cài Python/Node. Lần đầu mở cần mạng để tải bộ chạy Python (~10 MB, sau đó trình duyệt lưu đệm).`;
});

// ================================================================ TẠO KHUNG
function b64(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
function openFileBytes() {
  let to;
  const limit = new Promise((_, rej) => { to = setTimeout(() => rej(new Error("Excel không trả file đang mở sau 2 phút – bấm Lưu (Ctrl+S) rồi thử lại, hoặc dùng \"Chọn file BOQ…\".")), 120000); });
  return Promise.race([readOpenFile(), limit]).finally(() => clearTimeout(to));
}
function readOpenFile() {
  return new Promise((res, rej) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4 * 1024 * 1024 }, (r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) return rej(new Error(r.error && r.error.message || "Không đọc được file đang mở"));
      const f = r.value, n = f.sliceCount, parts = [];
      let i = 0;
      const next = () => f.getSliceAsync(i, (s) => {
        if (s.status !== Office.AsyncResultStatus.Succeeded) { f.closeAsync(); return rej(new Error("Lỗi đọc file: " + (s.error && s.error.message))); }
        parts.push(new Uint8Array(s.value.data));
        if (++i < n) next();
        else {
          f.closeAsync();
          const out = new Uint8Array(parts.reduce((a, p) => a + p.length, 0));
          let o = 0; for (const p of parts) { out.set(p, o); o += p.length; }
          res(out);
        }
      });
      next();
    });
  });
}

async function loadBoq(bytes, name, fromOpen = false) {
  // Quét xong mới nhận file (lỗi ngầm 15.12.2026: file hỏng thay mất file cũ trong khi bước 2–4 của file cũ vẫn hiện,
  // bấm Dựng khung sẽ chạy trên file hỏng). Quét lỗi -> ẩn bước 2–4, không giữ trạng thái nửa vời.
  $("k-result").classList.add("hidden");
  status("Đang quét file (phân loại sheet, nhận cột)…", "busy");
  let scan;
  try { scan = await py("scan", { bytes: bytes.slice() }); }
  catch (e) {
    S.bytes = null; S.scan = null; S.result = null;
    ["k-step2", "k-step3", "k-step4"].forEach((id) => $(id).classList.add("hidden"));
    $("k-fileinfo").innerHTML = `Không đọc được: <b>${esc(name)}</b>`;
    throw e;
  }
  S.bytes = bytes; S.fileName = name; S.result = null; S.fromOpen = fromOpen;   // fromOpen: được phép ghi khung thẳng vào file đang mở
  $("k-fileinfo").innerHTML = `Đang dùng: <b>${esc(name)}</b> (${(bytes.length / 1048576).toFixed(1)} MB)`;
  S.scan = scan;
  S.roles = defaultRoles(S.scan);
  renderFactors();
  renderSheets();
  // Mỗi file là một lần hỏi mới: tên dự án theo file vừa nạp, câu "có tạo sheet RATE" BỎ CHỌN để buộc trả lời lại
  // (lỗi 14.12.2026: đổi file trong cùng pane vẫn giữ tên dự án + câu RATE của file trước)
  $("k-project").value = name.replace(/\.xls[xm]?$/i, "").slice(0, 60);
  document.querySelectorAll('input[name="k-rate"]').forEach((r) => { r.checked = false; });
  ["k-step2", "k-step3", "k-step4"].forEach((id) => $(id).classList.remove("hidden"));
  const n = S.scan.sheets.length, mep = Object.values(S.roles).filter((r) => r.role === "MEP" || r.role === "MEP_NOCODE").length;
  status(`Đã quét ${n} sheet: đề xuất dựng khung ${mep} sheet. Kiểm tra bước 2–4 rồi bấm "Dựng khung".`, "ok");
}

$("k-file").onchange = (e) => {
  const f = e.target.files[0];
  if (!f) return;
  guard("Đang đọc file…", async () => loadBoq(new Uint8Array(await f.arrayBuffer()), f.name));
  e.target.value = "";
};
$("k-useopen").onclick = () => guard("Đang đọc file đang mở…", async () => {
  if (!S.inExcel) throw new Error("Chức năng này chỉ có khi chạy trong Excel");
  const url = Office.context.document.url || "BOQ.xlsx";
  await loadBoq(await openFileBytes(), url.split(/[\\/]/).pop(), true);
});

function renderFactors() {
  const f = S.scan.cfg.factors, custom = document.querySelector('input[name="k-fac"]:checked').value === "custom";
  const lab = (t) => { const [a, b] = String(t).split("|"); return `<b>${esc(a)}</b><small>${esc(b || " ")}</small>`; };
  $("k-factors").className = custom ? "grid3" : "";
  if (!custom) {                       // mặc định: chỉ hiện gọn giá trị (không cần 6 ô nhập bị khóa)
    $("k-factors").innerHTML = `<div class="facs">${Object.entries(f).map(([k, v]) =>
      `<span>${esc(String(FACTOR_LABELS[k] || k).split("|")[0])}<b>${esc(v)}</b></span>`).join("")}`
      + `<span>Head Office<b>${(S.scan.cfg.head_office * 100).toFixed(1)}%</b></span></div>`
      + `<input id="k-ho" type="hidden" value="${(S.scan.cfg.head_office * 100).toFixed(1)}">`;
    return;
  }
  $("k-factors").innerHTML = Object.entries(f).map(([k, v]) =>
    `<label class="fac">${lab(FACTOR_LABELS[k] || k)}<input data-f="${k}" type="number" step="any" value="${v}" ${custom ? "" : "disabled"}></label>`).join("")
    + `<label class="fac">${lab("Head Office|% chi phí VP")}<input id="k-ho" type="number" step="any" value="${(S.scan.cfg.head_office * 100).toFixed(1)}" ${custom ? "" : "disabled"}></label>`;
}
document.querySelectorAll('input[name="k-fac"]').forEach((r) => r.onchange = () => S.scan && renderFactors());

const COL_SHORT = { qty: "KL", mat: "Vật tư", lab: "Nhân công", tot: "Tổng", amt: "T.tiền" };
const ROLE_OPTS =[["MEP", "Dựng khung"], ["MEP_NOCODE", "Dựng – không gán mã"], ["SUMMARY", "Tổng hợp"], ["KEEP", "Giữ nguyên"], ["DELETE", "Xóa sheet"]];
// Bước 3: nhóm theo vai trò, mỗi sheet 1 dòng gọn; chi tiết (mã hệ, mã chung, mục MEP) mở khi bấm ▸
// sheet MEP add-in chưa xác định đủ cột -> nhóm "Cần chọn cột" luôn hiện (không vùi trong "Giữ nguyên" đang thu gọn)
const needCols = (s, rr) => /MEP/.test(s.kind) && !!(s.cols && s.cols.unit) && missingCols(s, rr).length > 0;
const GROUPS = [["build", "Dựng khung", (r) => r === "MEP" || r === "MEP_NOCODE"],
  ["fix", "Cần chọn cột – gõ chữ cái cột để dựng khung", (r, s, rr) => r === "KEEP" && needCols(s, rr)],
  ["sum", "Bảng tổng hợp", (r) => r === "SUMMARY"],
  ["del", "Xóa sheet", (r) => r === "DELETE"], ["keep", "Giữ nguyên", (r, s, rr) => r === "KEEP" && !needCols(s, rr)]];
const SYSN = Object.fromEntries(SYSTEMS);
function shortReason(s) {
  if (!s.reason) return "";
  if (s.system === "AUTO") return "Nhiều hệ – tự nhận theo mục";
  const parts = s.reason.split(/;\s*/).filter((x) => x && !x.startsWith("…"));
  return niceSec(parts[0] || "") + (parts.length > 1 ? `  +${parts.length - 1} mục` : "");
}
const ACR = /\b(mep|mepf|lv|mv|hv|elv|pccc|hvac|acmv|wc|ups|ats|lpg|hdpe|upvc|ppr|cctv|bms|fa)\b/gi;
function niceSec(x) {   // "C. STORM DRAINAGE SYSTEM" -> "C · Storm drainage system" (giữ chữ viết tắt)
  const m = x.match(/^([A-Z0-9.]+)\.\s*(.*)$/);
  const t = (m ? m[2] : x).toLowerCase().replace(/^./, (c) => c.toUpperCase()).replace(ACR, (w) => w.toUpperCase());
  return m ? `${m[1]} · ${t}` : t;
}
function renderSheets() {
  S.open = S.open || {};
  const item = (s, i) => {
    const r = S.roles[s.sheet] || { role: "KEEP" };
    const isMep = r.role === "MEP" || r.role === "MEP_NOCODE";
    // sheet trông như bảng khối lượng (có cột ĐVT): cho xem/sửa cột; thiếu cột -> mở sẵn để người dùng gõ chữ cái cột
    const cand = !!(s.cols && s.cols.unit), fr = isFrameable(s, r), miss = cand ? missingCols(s, r) : [];
    if (cand && miss.length && S.open[s.sheet] === undefined && /MEP/.test(s.kind)) S.open[s.sheet] = true;
    const code = r.code || (r.role === "MEP_NOCODE" ? "MIX" : s.system);
    const title = (s.title || "").trim();
    let meta = "";
    if (isMep) meta = s.system === "PART" || code === "PART" ? `Chỉ mục MEP: ${esc(shortReason(s))}` : code === "AUTO" ? "Nhiều hệ – tự nhận theo mục" : esc(SYSN[code] || code);
    else if (title && fold(title) !== fold(s.sheet)) meta = esc(title.slice(0, 90));
    const flags = (cand && miss.length ? `<span class="flag" title="Thiếu cột ${esc(miss.map((k) => COL_LABELS[k]).join(", "))} – bấm ▸ rồi gõ chữ cái cột">thiếu cột ${esc(miss.map((k) => COL_SHORT[k]).join(", "))}</span>` : "")
      + (cand && !miss.length && (s.guessed || []).length && !(r.cols && Object.keys(r.cols).length)
        ? `<span class="flag ok" title="Chữ tiêu đề không rõ – add-in suy theo công thức/vị trí cột: ${esc(s.guessed.map((k) => COL_LABELS[k] || k).join(", "))}. Bấm ▸ để xem.">đã suy cột</span>` : "")
      + (DELETE_HINT.test(fold(s.title + " " + s.sheet)) && r.role !== "DELETE" ? `<span class="flag" title="Dự án trước từng xóa sheet loại này">gợi ý xóa</span>` : "")
      + (r.force_code ? `<span class="flag ok" title="Mọi dòng gán mã này">mã ${esc(r.force_code)}</span>` : "");
    const canOpen = isMep || cand;
    const open = canOpen && S.open[s.sheet];
    const ec = effectiveCols(s, r);
    const colEdit = cand ? `<div class="sr-cols">
          <div class="sr-cols-h">Cột (tiêu đề hàng ${esc(s.header_row || "?")}) – gõ chữ cái nếu sai/thiếu</div>
          ${FRAME_KEYS.map((k) => `<label class="${ec[k] ? "" : "miss"}" title="${esc(COL_LABELS[k])}">${esc(COL_SHORT[k])}<input data-i="${i}" data-col="${k}" maxlength="3" value="${esc(ec[k] || "")}" placeholder="?"></label>`).join("")}
        </div>` : "";
    const detail = open ? `<div class="sr-detail">
        ${s.reason && s.system === "PART" ? `<ul class="sr-full">${s.reason.split(/;\s*/).filter(Boolean).map((x) => `<li>${esc(niceSec(x))}</li>`).join("")}</ul>` : ""}
        ${isMep ? `<div class="sr-code">
          <label>Mã hệ<select data-i="${i}" data-k="code">${(r.role === "MEP_NOCODE" ? [["MIX", "Lẫn MEP"]] : []).concat(SYSTEMS).map(([v, t]) => `<option value="${v}" ${v === code ? "selected" : ""}>${v} – ${t}</option>`).join("")}</select></label>
          <label>Mã chung<input data-i="${i}" data-k="force_code" placeholder="tùy chọn" title="Gán 1 mã cho mọi dòng của sheet (XLNT → WTS, Hồ bơi → SWIMMING)" value="${esc(r.force_code || "")}"></label>
        </div>` : ""}${colEdit}</div>` : "";
    return `<div class="sr ${isMep ? "is-mep" : ""} ${r.role === "DELETE" ? "is-del" : ""} ${open ? "open" : ""}">
      <div class="sr-main">
        ${canOpen ? `<button class="sr-tog" data-tog="${esc(s.sheet)}" title="Mã hệ / cột của sheet">${open ? "▾" : "▸"}</button>` : `<span class="sr-tog off"></span>`}
        <div class="sr-txt"${canOpen ? ` data-tog="${esc(s.sheet)}"` : ""}>
          <div class="sr-name">${esc(s.sheet)}${isMep ? `<span class="code">${esc(code)}</span>` : ""}</div>
          ${meta || flags ? `<div class="sr-meta" title="${esc(s.reason || title)}">${flags}${meta}</div>` : ""}
        </div>
        <select class="sr-role" data-i="${i}" data-k="role">${ROLE_OPTS.map(([v, t]) => `<option value="${v}" ${v === r.role ? "selected" : ""} ${(v.startsWith("MEP") && !fr) ? "disabled" : ""}>${t}</option>`).join("")}</select>
      </div>${detail}</div>`;
  };
  const list = S.scan.sheets.map((s, i) => [s, i]);
  $("k-sheets").innerHTML = GROUPS.map(([key, label, f]) => {
    const g = list.filter(([s]) => { const rr = S.roles[s.sheet] || { role: "KEEP" }; return f(rr.role, s, rr); });
    if (!g.length) return "";
    const body = g.map(([s, i]) => item(s, i)).join("");
    const head = `<span class="g-lbl">${label}</span><span class="g-n">${g.length}</span>`;
    if (key === "keep") return `<details class="sg sg-keep" ${S.keepOpen ? "open" : ""}><summary>${head}<span class="g-hint">bấm để xem</span></summary>${body}</details>`;
    return `<div class="sg sg-${key}"><div class="sg-h">${head}</div>${body}</div>`;
  }).join("");
  const det = $("k-sheets").querySelector("details");
  if (det) det.ontoggle = () => { S.keepOpen = det.open; };
  $("k-sheets").querySelectorAll("[data-tog]").forEach((el) => el.onclick = () => { S.open[el.dataset.tog] = !S.open[el.dataset.tog]; renderSheets(); });
  $("k-sheets").querySelectorAll("select,input").forEach((el) => el.onchange = () => {
    const s = S.scan.sheets[+el.dataset.i], r = S.roles[s.sheet] = S.roles[s.sheet] || { role: "KEEP" };
    if (el.dataset.col) {                       // người dùng gõ chữ cái cột
      const was = isFrameable(s, r);
      r.cols = Object.assign({}, r.cols, { [el.dataset.col]: el.value.trim().toUpperCase() });
      if (!was && isFrameable(s, r) && r.role === "KEEP" && /MEP/.test(s.kind)) { r.role = "MEP"; r.code = s.system || "E"; }
      S.open[s.sheet] = true;
      return renderSheets();
    }
    r[el.dataset.k] = el.value;
    if (el.dataset.k === "role") { if (r.role === "MEP") r.code = s.system || "E"; if (r.role === "MEP_NOCODE") r.code = "MIX"; }
    renderSheets();
  });
  const mixed = S.scan.sheets.filter((s) => (S.roles[s.sheet] || {}).role === "MEP_NOCODE");
  const kinds = S.scan.layout_kinds;
  const w = [];
  if (mixed.length) w.push(`<b>${mixed.map((s) => esc(s.sheet)).join(", ")}</b>: dựng khung không tự gán mã – dòng chưa có mã sẽ báo #N/A tới khi bạn gán.`);
  // thông tin (add-in tự xử lý, nhiều kiểu bố cục) gói gọn – bấm mới xem; chỉ việc CẦN người dùng làm mới hiện thẳng
  const info = (S.scan.notes || []).map(esc);
  if (kinds > 1) info.push(`Các sheet MEP có ${kinds} kiểu bố cục cột – mỗi sheet dựng theo đúng cột của chính nó.`);
  const infoHtml = info.length ? `<details class="notes"><summary>Add-in tự xử lý ${info.length} mục</summary><div>• ${info.join("<br>• ")}</div></details>` : "";
  $("k-sheetwarn").innerHTML = w.join("<br><br>") + (w.length && infoHtml ? "<br>" : "") + infoHtml;
  $("k-sheetwarn").className = w.length ? "warn" : (info.length ? "" : "hidden");
}

function answers() {
  const custom = document.querySelector('input[name="k-fac"]:checked').value === "custom";
  const factors = {};
  if (custom) document.querySelectorAll("#k-factors input[data-f]").forEach((i) => factors[i.dataset.f] = i.value);
  const rate = document.querySelector('input[name="k-rate"]:checked');
  const suppliers = {};
  $("k-supp").value.split(/\n/).forEach((ln) => {
    const m = ln.match(/^\s*([A-Za-z]+)\s*:\s*(.+)$/);
    if (m) suppliers[m[1].toUpperCase()] = m[2].split(/[,;]/).map((x) => x.trim()).filter(Boolean).slice(0, 7);
  });
  return {
    project_name: $("k-project").value, revision_label: $("k-rev").value, prev_label: $("k-prev").value,
    gfa_m2: $("k-gfa").value, factors, head_office: custom && $("k-ho") ? Number($("k-ho").value) / 100 : null,
    rate_sheet: rate ? rate.value === "yes" : undefined,
    clean_names: document.querySelector('input[name="k-names"]:checked').value,
    index_position: $("k-pos").value, suppliers, roles: S.roles,
  };
}

$("k-build").onclick = () => guard("Đang kiểm tra lựa chọn…", async () => {
  if (!S.scan) throw new Error("Chưa chọn file BOQ");
  const { cfg, errors, warnings } = makeCfg(S.scan, answers());
  $("k-errors").innerHTML = errors.map(esc).join("<br>");
  $("k-errors").classList.toggle("hidden", !errors.length);
  if (!cfg) return status("Còn " + errors.length + " mục cần xử lý (xem khung đỏ ở bước 4).", "bad");
  if (warnings.length && !(await ask(warnings.join("\n\n") + "\n\nTiếp tục dựng khung?"))) return status("Đã hủy.", "");
  if (cfg.delete_sheets.length && !(await ask(`XÁC NHẬN XÓA ${cfg.delete_sheets.length} sheet trong FILE KẾT QUẢ:\n- ${cfg.delete_sheets.join("\n- ")}\n\n(File gốc không bị thay đổi.)`))) return status("Đã hủy.", "");
  const inplace = S.inExcel && S.fromOpen;
  if (inplace) {
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.13"))
      throw new Error("Excel này chưa hỗ trợ ghi thẳng vào file (cần ExcelApi 1.13). Dùng \"Chọn file BOQ…\" để có file kết quả mới.");
    if (!(await ask("DỰNG KHUNG VÀ GHI THẲNG VÀO FILE ĐANG MỞ\n\nAdd-in dựng khung từ bản đã LƯU gần nhất rồi thay các sheet trong file đang mở bằng bản có khung (thay đổi chưa lưu sẽ mất – nếu có, bấm Hủy, Ctrl+S rồi chạy lại).\n\n" +
        "File trên ổ đĩa chỉ đổi khi bạn bấm Lưu. Không ưng: đóng file, chọn KHÔNG LƯU.", "Dựng & ghi vào file", "Hủy"))) return status("Đã hủy.", "");
  }
  status("Đang dựng khung… (file lớn có thể mất 30 giây – vài phút, Excel vẫn dùng được)", "busy");
  $("k-result").classList.add("hidden");                       // ẩn kết quả lần trước để không nhầm
  const btn = $("k-build"), label = btn.textContent, t0 = Date.now();
  btn.disabled = true;                                         // chống bấm nhiều lần; nút hiện tiến trình ngay tại chỗ bấm
  const lockIn = (on) => { $("k-file").disabled = on; $("k-useopen").disabled = on; $("k-file").parentElement.classList.toggle("disabled", on); };
  lockIn(true);                                                // đang dựng: không cho đổi file giữa chừng (tránh kết quả lẫn file)
  const tick = setInterval(() => { btn.innerHTML = `<span class="spin"></span>Đang dựng khung… ${Math.round((Date.now() - t0) / 1000)} giây`; }, 500);
  try {
    const r = await py("build", { bytes: S.bytes.slice(), cfg });
    S.result = { bytes: r.bytes, report: r.report, name: outputName(S.fileName, cfg), cfg };
    if (inplace) {
      clearInterval(tick);
      btn.innerHTML = '<span class="spin"></span>Đang ghi khung vào file…';
      status("Đang ghi khung vào file đang mở…", "busy");
      await writeInPlace();
    }
    renderResult((Date.now() - t0) / 1000, inplace);
  } finally {
    clearInterval(tick);
    lockIn(false);
    btn.disabled = false;
    btn.textContent = label;
  }
});

function renderResult(sec, wrote = false) {
  const { report: rp, cfg } = S.result, t = rp.total || {}, L = rp.log || {};
  const pct = t.items ? Math.round(100 * (t.coded || 0) / t.items) : 0;
  const list = (title, arr, max = 30) => arr && arr.length ? `<details><summary>${esc(title)} (${arr.length})</summary><div class="log">${arr.slice(0, max).map(esc).join("\n")}${arr.length > max ? `\n… và ${arr.length - max} dòng nữa (xem file _log)` : ""}</div></details>` : "";
  $("k-summary").innerHTML = `<div class="kpi">
      <div><b>${Object.keys(rp.sheets || {}).length}</b><span>sheet MEP</span></div>
      <div><b>${t.items || 0}</b><span>dòng hạng mục</span></div>
      <div><b>${pct}%</b><span>đã gán mã</span></div>
      <div><b>${cfg.rate_sheet ? "Có" : "Không"}</b><span>sheet RATE</span></div></div>
    <div class="muted">Vùng làm việc từ cột <b>${esc(rp.workspace_start)}</b> · ${sec.toFixed(0)} giây · file: <b>${esc(S.result.name)}</b></div>
    ${t.nocode ? `<div class="warn">${t.nocode} dòng CHƯA gán mã (tô hồng) – sẽ báo #N/A cho tới khi gán mã ${cfg.rate_sheet ? "ở RATE cột F" : "ở cột Code1_Sys"}.</div>` : ""}
    ${list("Dòng chưa gán mã", L.nocode)}${list("Mã cần xem lại (khác hệ / khác dòng cha)", L.doubt, 60)}${list("Cảnh báo", L.warn)}${list("Ghi chú CĐT ngoài form (giữ tại chỗ hoặc dời ra sau vùng làm việc)", L.cdt_notes)}
    ${list("Tham chiếu tới sheet đã xóa (để trống)", L.deleted_ref)}${list("Mã mới chưa có trong thư viện", L.newcode)}`;
  $("k-log").textContent = (L.info || []).join("\n");
  $("k-result").classList.remove("hidden");
  $("k-result").scrollIntoView({ behavior: "smooth" });
  $("k-inplace").classList.add("hidden");
  const head = `${Object.keys(rp.sheets || {}).length} sheet MEP · ${t.items || 0} dòng hạng mục · ${pct}% đã gán mã` + (t.nocode ? `\n${t.nocode} dòng chưa gán mã (tô hồng).` : "");
  if (wrote) {
    status("✔ ĐÃ GHI KHUNG VÀO FILE ĐANG MỞ – kiểm tra rồi bấm Lưu (Ctrl+S).", "ok");
    if (S.inExcel) setTimeout(() => ask(`✔ ĐÃ GHI KHUNG VÀO FILE ĐANG MỞ (${sec.toFixed(0)} giây)\n\n${head}\n\nKiểm tra trong file rồi bấm Lưu (Ctrl+S). Không ưng: đóng file, chọn KHÔNG LƯU.`, "OK", ""), 50);
    return;
  }
  status("✔ Dựng khung xong (chưa nằm trong file nào) – bấm \"Mở thành file mới\" hoặc \"Tải file về\".", "ok");
  if (S.inExcel) setTimeout(async () => {
    if (await ask(`✔ DỰNG KHUNG XONG (${sec.toFixed(0)} giây)\n\n${head}\n\nKhung CHƯA nằm trong file nào. Mở kết quả thành file mới trong Excel?`, "Mở thành file mới", "Để sau")) $("k-open").click();
  }, 50);
}

$("k-open").onclick = () => guard("Đang mở file kết quả…", async () => {
  if (!S.inExcel) throw new Error("Chỉ mở được khi chạy trong Excel – dùng \"Tải file về\"");
  await Excel.createWorkbook(b64(S.result.bytes));
  status(`Đã mở file kết quả (chưa lưu). Bấm Lưu và đặt tên: ${S.result.name}`, "ok");
});

// Ghi khung THẲNG vào file đang mở (như add-in cũ): thay toàn bộ sheet của workbook bằng sheet đã dựng khung.
// Chỉ khi khung được dựng từ "Dùng file đang mở". File trên ổ đĩa chỉ đổi khi người dùng bấm Lưu.
async function writeInPlace() {
  const data = b64(S.result.bytes), names = (S.result.report && S.result.report.names) || [];
  const want = Object.keys(S.result.report.sheets || {});           // sheet MEP phải có khung sau khi ghi
  await Excel.run(async (ctx) => {
    const wb = ctx.workbook, wss = wb.worksheets;
    wss.load("items/name,items/visibility");
    wb.names.load("items/name");
    await ctx.sync();
    const old = wss.items.map((w, i) => ({ w, name: w.name, vis: w.visibility, tmp: "~TPMOLD" + i }));
    // 1) đổi tên sheet cũ (không xóa) để tên mới không trùng
    old.forEach((o) => { o.w.name = o.tmp; });
    await ctx.sync();
    // xóa mọi sheet đã chèn (không phải sheet cũ ~TPMOLD) – dùng khi chèn lỗi
    const dropInserted = async () => {
      wss.load("items/name"); await ctx.sync();
      wss.items.filter((w) => !w.name.startsWith("~TPMOLD")).forEach((w) => w.delete());
      await ctx.sync();
    };
    try {
      try {
        wb.insertWorksheetsFromBase64(data, { positionType: Excel.WorksheetPositionType.end });
        await ctx.sync();
      } catch (eAll) {
        // Chèn cả file một lần thất bại ("internal error"…) -> chèn lại TỪNG sheet theo thứ tự để không phụ thuộc giới hạn
        // một lệnh của Excel và chỉ ra đúng sheet gây lỗi (chốt 15.12.2026 – lỗi file xuất từ Google Sheets)
        console.warn("chèn cả file lỗi, chèn từng sheet", eAll);
        await dropInserted();
        const order = (S.result.report && S.result.report.sheet_order) || [];
        if (!order.length) throw eAll;
        for (const nm of order) {
          try {
            wb.insertWorksheetsFromBase64(data, { positionType: Excel.WorksheetPositionType.end, sheetNamesToInsert: [nm] });
            await ctx.sync();
          } catch (e1) {
            throw new Error(`Excel không nhận sheet "${nm}" (${e1.message || e1})`);
          }
        }
      }
      // 2) kiểm tra: sheet MEP có tiêu đề vùng làm việc "UNIT RATE SELECTED"
      wss.load("items/name"); await ctx.sync();
      const have = new Set(wss.items.map((w) => w.name));
      const miss = want.filter((n) => !have.has(n));
      if (miss.length) throw new Error("Chèn sheet thiếu: " + miss.join(", "));
      const probe = wss.getItem(want[0]).getUsedRange(); probe.load("values"); await ctx.sync();
      if (!probe.values.some((row) => row.some((v) => String(v).includes("UNIT RATE SELECTED"))))
        throw new Error("Sheet " + want[0] + " sau khi chèn không có vùng làm việc");
    } catch (e) {
      // khôi phục: xóa phần đã chèn, trả tên sheet cũ
      try {
        await dropInserted();
        old.forEach((o) => { o.w.name = o.name; }); await ctx.sync();
      } catch (e2) { console.error("khôi phục", e2); }
      throw new Error("Ghi vào file KHÔNG thành công, file đang mở giữ nguyên. Chi tiết: " + (e.message || e) + ". Dùng \"Mở thành file mới\".");
    }
    // 3) xóa sheet cũ + name cũ, thêm name mới, tính lại
    wss.getFirst().activate();
    await ctx.sync();
    old.forEach((o) => { if (o.vis !== "Visible") o.w.visibility = "Visible"; });
    await ctx.sync();
    old.forEach((o) => o.w.delete());
    wb.names.items.forEach((n) => n.delete());
    await ctx.sync();
    for (const [n, ref] of names) { try { wb.names.add(n, "=" + ref); await ctx.sync(); } catch (e) { console.warn("name", n, e); } }
    wb.application.calculate(Excel.CalculationType.fullRebuild);
    await ctx.sync();
  });
}
// Nút dự phòng (khung đã dựng nhưng chưa ghi): ghi vào file đang mở
$("k-inplace").onclick = () => guard("Đang ghi khung vào file đang mở…", async () => {
  if (!S.inExcel || !S.fromOpen) throw new Error("Chỉ ghi vào file đang mở khi khung được dựng từ \"Dùng file đang mở\"");
  await writeInPlace();
  status("✔ ĐÃ GHI KHUNG VÀO FILE ĐANG MỞ – kiểm tra rồi bấm Lưu (Ctrl+S).", "ok");
});
$("k-download").onclick = () => {
  if (!S.result || !S.result.bytes) return status("Chưa có khung để tải – bấm \"Dựng khung\" trước.", "bad");
  const blob = new Blob([S.result.bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: S.result.name });
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
};

// ================================================================ ĐIỀN GIÁ
const MAXCOL = 80;          // đọc tới cột CB – đủ cho form + vùng làm việc
async function readSheets(scope) {
  return Excel.run(async (ctx) => {
    const wss = ctx.workbook.worksheets;
    let list;
    if (scope === "active") { const a = wss.getActiveWorksheet(); a.load("name"); await ctx.sync(); list = [a.name]; }
    else { wss.load("items/name,items/visibility"); await ctx.sync(); list = wss.items.map((w) => w.name); }
    const out = [];
    for (const name of list) {
      const ws = wss.getItem(name), ur = ws.getUsedRangeOrNullObject(true);
      ur.load("rowIndex,rowCount,columnIndex,columnCount");
      await ctx.sync();
      if (ur.isNullObject) continue;
      const rows = ur.rowIndex + ur.rowCount, cols = Math.min(ur.columnIndex + ur.columnCount, MAXCOL);
      const head = ws.getRangeByIndexes(0, 0, Math.min(rows, 20), cols);
      head.load("values");
      await ctx.sync();
      if (!head.values.some((r) => r.some((v) => fold(v) === "from rate sheet"))) continue;   // sheet chưa dựng khung WEC
      const rg = ws.getRangeByIndexes(0, 0, rows, cols);
      rg.load("values,formulas");
      await ctx.sync();
      out.push({ name, values: rg.values, formulas: rg.formulas });
    }
    return out;
  });
}

$("g-plan").onclick = () => guard("Đang đọc sheet…", async () => {
  if (!S.inExcel) throw new Error("Chức năng Điền giá chạy trên file đang mở trong Excel");
  const scope = document.querySelector('input[name="g-scope"]:checked').value;
  const sheets = await readSheets(scope);
  if (!sheets.length) throw new Error(scope === "active" ? "Sheet đang chọn chưa có nhóm FROM RATE SHEET (chưa dựng khung WEC)" : "Không có sheet nào đã dựng khung WEC");
  status("Đang lập kế hoạch chọn giá…", "busy");
  S.plan = await py("plan", { sheets, audit: true });
  renderPlan();
});

function renderPlan() {
  const P = S.plan.sheets;
  let w = 0, c = 0, np = 0, v = 0, au = 0;
  P.forEach((p) => { w += p.writes.length; c += p.conflicts.length; np += p.no_price.length; v += p.vtp.length; au += (p.audit || []).length; });
  $("g-summary").innerHTML = `<div class="kpi"><div><b>${w}</b><span>ô sẽ ghi</span></div><div><b>${c}</b><span>ô cần hỏi</span></div>
    <div><b>${np}</b><span>dòng chưa có giá</span></div><div><b>${v}</b><span>dòng vật tư phụ</span></div></div>
    ${au ? `<div class="warn">${au} ô giá đang dùng MAX/MIN/ROUND (Phần G) – xem từng sheet bên dưới.</div>` : ""}`;
  $("g-detail").innerHTML = P.map((p, si) => {
    if (!p.ok) return `<div class="card"><b>${esc(p.sheet)}</b>: <span class="muted">${esc(p.info.join("; "))}</span></div>`;
    const it = (addr, body) => `<div class="it" data-s="${esc(p.sheet)}" data-a="${esc(addr)}">${body}</div>`;
    const conf = p.conflicts.map((x, i) => it(x.addr, `<input type="checkbox" data-si="${si}" data-ci="${i}" title="Ghi đè ô này">
        <code>${esc(x.addr)}</code><span>đang: <code>${esc(String(x.current).slice(0, 60))}</code> → <code>${esc(x.proposed)}</code> <span class="why">${esc(x.reason)}</span></span>`)).join("");
    const chosen = p.chosen.map((x) => it("P" + x.row, `<code>${esc(p.cols.P + x.row)}</code><span>= <code>${esc(x.cell)}</code> (${Number(x.price).toLocaleString("vi-VN")})</span>`)).join("");
    const vtp = p.vtp.map((x) => it(p.cols.P + x.row, `<code>dòng ${x.row}</code><span>phạm vi ${esc(x.range)}: <code>${esc(x.P)}</code></span>`)).join("");
    const nop = p.no_price.map((x) => it(p.cols.P + x.row, `<code>dòng ${x.row}</code><span class="muted">${esc(x.desc)}</span>`)).join("");
    const aud = (p.audit || []).map((x) => it(x.addr, `<code>${esc(x.addr)}</code><span class="why">${esc(x.formula)}</span>`)).join("");
    return `<details open><summary><b>${esc(p.sheet)}</b> – ghi ${p.writes.length}, cần hỏi ${p.conflicts.length}, chưa có giá ${p.no_price.length} <span class="muted">(P=${esc(p.cols.P)}, Q=${esc(p.cols.Q)}, SUPP ${esc(p.cols.SUPP)}, SUBC1 LABOR=${esc(p.cols.SUBC1_LAB)}, dòng ${esc(p.range)})</span></summary>
      ${conf ? `<div class="sub">Ô cần hỏi – tick để ghi đè <label class="radio" style="display:inline-flex;font-weight:400"><input type="checkbox" class="allc" data-si="${si}"> chọn tất cả</label></div><div class="list">${conf}</div>` : ""}
      ${vtp ? `<div class="sub">Vật tư phụ</div><div class="list">${vtp}</div>` : ""}
      ${chosen ? `<details><summary>Giá đã chọn (${p.chosen.length})</summary><div class="list">${chosen}</div></details>` : ""}
      ${nop ? `<details><summary>Dòng chưa có giá SUPP – để trống (${p.no_price.length})</summary><div class="list">${nop}</div></details>` : ""}
      ${aud ? `<details open><summary>Ô giá có MAX/MIN/ROUND (${p.audit.length})</summary><div class="list">${aud}</div></details>` : ""}
      ${p.info.length ? `<div class="hint">${p.info.map(esc).join("<br>")}</div>` : ""}</details>`;
  }).join("");
  $("g-detail").querySelectorAll(".it").forEach((el) => el.onclick = (e) => { if (e.target.tagName !== "INPUT") goTo(el.dataset.s, el.dataset.a); });
  $("g-detail").querySelectorAll(".allc").forEach((el) => el.onchange = () =>
    $("g-detail").querySelectorAll(`input[data-si="${el.dataset.si}"][data-ci]`).forEach((x) => x.checked = el.checked));
  $("g-result").classList.remove("hidden");
  status(w + c ? "Xem lại kế hoạch rồi bấm \"Áp dụng vào Excel\". Bấm vào một dòng để nhảy tới ô đó." : "Không có ô nào cần ghi.", "ok");
}

function goTo(sheet, addr) {
  Excel.run(async (ctx) => { const ws = ctx.workbook.worksheets.getItem(sheet); ws.activate(); ws.getRange(addr).select(); await ctx.sync(); }).catch(() => {});
}

$("g-apply").onclick = () => guard("Đang ghi vào Excel…", async () => {
  if (!S.plan) return;
  const jobs = {};
  S.plan.sheets.forEach((p, si) => {
    if (!p.ok) return;
    const list = p.writes.map((x) => ({ addr: x.addr, f: x.formula }));
    p.conflicts.forEach((x, ci) => { const cb = $("g-detail").querySelector(`input[data-si="${si}"][data-ci="${ci}"]`); if (cb && cb.checked) list.push({ addr: x.addr, f: x.proposed }); });
    if (list.length) jobs[p.sheet] = list;
  });
  const n = Object.values(jobs).reduce((a, l) => a + l.length, 0);
  if (!n) return status("Không có ô nào để ghi.", "");
  if (!(await ask(`Ghi ${n} ô vào ${Object.keys(jobs).length} sheet? (Có nút "Hoàn tác lần áp dụng" ngay sau đó.)`))) return status("Đã hủy.", "");
  const undo = [];
  await Excel.run(async (ctx) => {
    for (const [sheet, list] of Object.entries(jobs)) {
      const ws = ctx.workbook.worksheets.getItem(sheet);
      const rs = list.map((x) => { const r = ws.getRange(x.addr); r.load("formulas,format/font/color"); return r; });
      await ctx.sync();
      rs.forEach((r, i) => {
        undo.push({ sheet, addr: list[i].addr, f: r.formulas[0][0], color: r.format.font.color });
        r.formulas = [[list[i].f]];
        r.format.font.color = "#0000FF";
      });
      await ctx.sync();
    }
  });
  S.undo = undo;
  $("g-undo").disabled = false;
  status(`Đã ghi ${n} ô (chữ xanh dương). Kiểm tra lại vài dòng; dòng vật tư phụ = 0 khi KL WEC còn trống.`, "ok");
});

$("g-undo").onclick = () => guard("Đang hoàn tác…", async () => {
  if (!S.undo) return;
  await Excel.run(async (ctx) => {
    for (const u of S.undo) { const r = ctx.workbook.worksheets.getItem(u.sheet).getRange(u.addr); r.formulas = [[u.f]]; if (u.color) r.format.font.color = u.color; }
    await ctx.sync();
  });
  status(`Đã hoàn tác ${S.undo.length} ô.`, "ok");
  S.undo = null;
  $("g-undo").disabled = true;
});

// ================================================================ ĐIỀN GIÁ NCC (dien_ncc.py – không dùng AI)
{
  const d = new Date();
  $("n-date").value = String(d.getDate()).padStart(2, "0") + "." + String(d.getMonth() + 1).padStart(2, "0");
}
// Báo giá: thả/chọn file -> đọc Tên NCC, Ngày báo giá, Hãng ngay trong báo giá (dien_ncc.quote_meta, chốt 17.12.2026).
// Các ô khác (chiết khấu, hậu tố, tỷ giá…) chỉ áp dụng khi người dùng tự gõ.
async function quotePages(f, bytes) {
  const { pdfLines } = await import("./pdftext.mjs" + QV);
  return pdfLines(bytes);
}
const NDROP = createDropzone($("n-drop"), {
  input: $("n-file"), accept: [".xlsx", ".xlsm", ".pdf"], label: "Chọn hoặc thả file báo giá", hint: "Excel hoặc PDF",
  onFile: async (f) => {
    S.qfile = f; S.qpages = null;
    const bytes = new Uint8Array(await f.arrayBuffer());
    const args = /\.pdf$/i.test(f.name) ? { pdf_pages: (S.qpages = await quotePages(f, bytes)) } : { bytes };
    let M = { ncc: "", date: "", brand: "", why: {} };
    status("Đang đọc Tên NCC, ngày, hãng trong báo giá" + (f.size > 500000 ? " (file lớn, có thể mất 10–30 giây)…" : "…"), "busy");
    try { M = await py("meta", { ...args, name: f.name }, args.bytes ? [bytes.buffer] : []); status("Đã đọc báo giá " + f.name, "ok"); }
    catch (e) { console.warn("meta", e); status("Không đọc được thông tin báo giá – gõ tay Tên NCC / Ngày", "ok"); }
    $("n-ncc").value = M.ncc || "";
    if (M.date) $("n-date").value = M.date;
    $("n-brand").value = "";   // nhãn tự theo hãng từng hạng mục báo giá; ô Hãng chỉ dùng cho dòng không ghi hãng
    const why = [];
    why.push(M.ncc ? "Tên NCC ← “" + (M.why.ncc || "") + "”" : "Không thấy tên NCC trong báo giá – gõ tay");
    why.push(M.date ? "Ngày ← " + (M.why.date === "tên file" ? "tên file" : "“" + (M.why.date || "") + "”") : "Không thấy ngày báo giá – kiểm tra ô Ngày");
    const B = M.brands || (M.brand ? [M.brand] : []);
    why.push(B.length ? "Nhãn tự theo hãng từng hạng mục (" + B.slice(0, 5).join(", ") + (B.length > 5 ? "…" : "") + ")" : "Báo giá không ghi hãng – nhãn dùng ô Hãng, trống thì tên NCC");
    $("n-meta").textContent = "Đọc từ báo giá: " + why.join(" · ") + ". Sửa nếu chưa đúng.";
    $("n-meta").classList.remove("hidden");
    if (!M.ncc) $("n-ncc").focus();
  },
});

$("n-plan").onclick = () => guard("Đang đọc báo giá…", async () => {
  if (!S.inExcel) throw new Error("Chức năng Điền giá chạy trên file đang mở trong Excel");
  if (!S.qfile) throw new Error("Chọn file báo giá trước (thả file vào ô báo giá)");
  const ncc = $("n-ncc").value.trim();
  if (!ncc) throw new Error("Nhập tên NCC (hiện trên nhãn cột SUPP)");
  const opts = { brand: $("n-brand").value.trim(), discount: $("n-disc").value.trim(), suffix: $("n-suffix").value.trim(),
    fee: $("n-fee").value, update: $("n-upd").checked, interp_cable: $("n-ncap").checked, interp_col: $("n-ncol").value.trim(),
    rate: $("n-rate").value.trim(), mult: $("n-mult").value.trim() };
  if (opts.interp_cable && !/^(SUPP\s*\d|[A-Za-z]{1,3}|ncc|cột ncc)$/i.test(opts.interp_col)) {
    $("n-ncol").focus();
    throw new Error("Nội suy giá: gõ cột cần điền giá nội suy (NCC = cột của NCC, hoặc VD V / SUPP5) rồi bấm Khớp báo giá lại.");
  }
  const bytes = new Uint8Array(await S.qfile.arrayBuffer());
  let args;
  if (/\.pdf$/i.test(S.qfile.name)) {
    status("Đang đọc chữ trong PDF…", "busy");
    const { pdfLines, ocrScanPages } = await import("./pdftext.mjs" + new URL(import.meta.url).search);
    let pdf_pages = S.qpages || await pdfLines(bytes);
    if (pdf_pages.some((p) => !p.length)) {
      // PDF scan (chốt 16.12.2026): OCR ngay trong add-in (Tesseract.js, miễn phí, không dùng AI); kết quả vẫn qua
      // đối chiếu SL x đơn giá = thành tiền + tổng; dòng không đối chiếu được -> "cần xem" / Chuyển cho Claude
      pdf_pages = await ocrScanPages(bytes, pdf_pages, (t) => status(t, "busy"));
      if (!pdf_pages.some((p) => p.length)) throw new Error("PDF scan: OCR không đọc được chữ – nhập tay hoặc dùng \"Chuyển cho Claude\".");
    }
    args = { pdf_pages };
  } else args = { bytes };
  const sheets = await readSheets("all");
  if (!sheets.length) throw new Error("Không có sheet nào đã dựng khung WEC (nhóm FROM RATE SHEET)");
  status("Đang khớp báo giá với " + sheets.length + " sheet…", "busy");
  S.nplan = await py("ncc", { ...args, sheets, ncc, date: $("n-date").value.trim(), opts }, args.bytes ? [bytes.buffer] : []);
  renderNcc();
});

// Phụ phí: HỎI trước (theo skill điền giá) – chưa chọn thì giá gốc
function feeBox(P) {
  if (!P.fees || !P.fees.length) return "";
  const fmt = (v) => Number(v).toLocaleString("vi-VN");
  // phụ phí theo phạm vi (16.12.2026): phí có tên đối tượng chỉ nhân cho hạng mục thuộc phạm vi đó
  const list = P.fees.map((f) => `${esc(f.desc)} (${fmt(f.amount)})`
    + (f.scope ? ` → chỉ áp cho ${f.n} hạng mục có "${esc(f.scope)}"` : (f.note ? ` → ${esc(f.note)}` : " → áp cho mọi hạng mục đã khớp"))
    + (f.factor ? `, hệ số ${f.factor}` : "")).join("; ");
  const scoped = P.fees.some((f) => f.scope);
  const how = P.factor ? `Đang nhân hệ số PRELIM <b>${P.factor}</b> (= 1 + ${fmt(P.fee_total)} / ${fmt(P.goods)} hàng đã khớp).`
    : (P.fee_mode === "prelim" && scoped) ? "Đang nhân PRELIM theo phạm vi từng phụ phí (xem trên)."
    : (P.fee_mode === "prelim" ? "Chưa tính được hệ số PRELIM – đang ghi giá gốc." : "<b>Chưa chọn cách tính phụ phí</b> – đang ghi giá gốc. Chọn \"Nhân hệ số PRELIM\" ở ô Phụ phí rồi bấm Khớp báo giá lại nếu cần.");
  return `<div class="hint bad"><b>Báo giá có phụ phí không có trong BOQ:</b> ${list}. ${how}</div>`;
}

function renderNcc() {
  const P = S.nplan;
  let sure = 0, rev = 0;
  P.sheets.forEach((p) => p.writes.forEach((w) => (w.sure ? sure++ : rev++)));
  const fmt = (v) => Number(v).toLocaleString("vi-VN");
  $("n-summary").innerHTML = `<div class="kpi"><div><b>${P.items}</b><span>hạng mục báo giá</span></div><div><b>${sure}</b><span>ô chắc chắn</span></div>
    <div><b>${rev}</b><span>ô cần xem</span></div><div><b>${P.unused.length}</b><span>báo giá chưa khớp</span></div></div>
    ${feeBox(P)}${P.check && P.check.msg ? `<div class="hint ${P.check.ok === false ? "bad" : ""}"><b>Đối chiếu:</b> ${esc(P.check.msg)}</div>` : ""}
    <div class="hint">${P.quote_info.map(esc).join("<br>")}</div>`;
  const body = P.sheets.filter((p) => p.writes.length || p.info.length).map((p, si) => {
    const it = p.writes.map((w, wi) => `<div class="it" data-s="${esc(p.sheet)}" data-a="${esc(w.addr)}">
        <input type="checkbox" data-si="${si}" data-wi="${wi}" ${w.sure ? "checked" : ""} title="Điền ô này">
        <code>${esc(w.addr)}</code><span>${w.interp ? '<span class="why" style="color:#c00">NỘI SUY</span> ' : ""}${esc(w.boq)} ← <b>${esc(w.formula || fmt(w.value))}</b>${w.overwrite ? ` <span class="why">ghi đè ${esc(String(w.old))}</span>` : ""} <span class="muted">${esc(w.quote)}${w.brand ? " · " + esc(w.brand) : ""}</span>
        ${w.why ? `<span class="why">${esc(w.why)}</span>` : ""}</span></div>`).join("");
    const nsure = p.writes.filter((w) => w.sure).length;
    return `<details ${p.writes.length < 60 ? "open" : ""}><summary><b>${esc(p.sheet)}</b> – chắc chắn ${nsure}, cần xem ${p.writes.length - nsure}</summary>
      ${it ? `<div class="list">${it}</div>` : ""}${p.info.length ? `<div class="hint">${p.info.map(esc).join("<br>")}</div>` : ""}</details>`;
  }).join("");
  const unused = P.unused.map((u) => `<div class="it"><code>${esc(u.ref)}</code><span>${esc(u.desc)} – ${fmt(u.price)}</span></div>`).join("");
  S.nshown = P.sheets.filter((p) => p.writes.length || p.info.length);
  $("n-detail").innerHTML = (body || `<div class="muted">Không khớp được hạng mục nào.</div>`)
    + (unused ? `<details><summary>Hạng mục báo giá chưa khớp – điền tay nếu cần (${P.unused.length})</summary><div class="list">${unused}</div></details>` : "");
  $("n-detail").querySelectorAll(".it[data-s]").forEach((el) => el.onclick = (e) => { if (e.target.tagName !== "INPUT") goTo(el.dataset.s, el.dataset.a); });
  $("n-result").classList.remove("hidden");
  status(sure + rev ? "Xem lại: ô \"cần xem\" chưa tick – tick nếu đúng rồi bấm \"Điền vào Excel\". Bấm một dòng để nhảy tới ô." : "Không khớp được hạng mục nào.", sure + rev ? "ok" : "");
}

$("n-ncap").onchange = () => $("n-ncol-w").classList.toggle("hidden", !$("n-ncap").checked);

$("n-apply").onclick = () => guard("Đang điền vào Excel…", async () => {
  if (!S.nshown) return;
  const jobs = [];
  S.nshown.forEach((p, si) => {
    const ws = p.writes.filter((w, wi) => { const cb = $("n-detail").querySelector(`input[data-si="${si}"][data-wi="${wi}"]`); return cb && cb.checked; });
    if (!ws.length) return;
    const addrs = new Set(ws.map((w) => w.addr));
    jobs.push({ sheet: p.sheet, writes: ws, labels: p.labels.filter((l) => (l.for || []).some((a) => addrs.has(a))) });
  });
  const n = jobs.reduce((a, j) => a + j.writes.length, 0);
  if (!n) return status("Chưa tick ô nào để điền.", "");
  if (!(await ask(`Điền ${n} giá vào ${jobs.length} sheet? (Có nút "Hoàn tác lần điền" ngay sau đó.)`))) return status("Đã hủy.", "");
  const undo = [], skipped = [];
  await Excel.run(async (ctx) => {
    for (const j of jobs) {
      const sh = ctx.workbook.worksheets.getItem(j.sheet);
      const cells = [...j.writes.map((w) => ({ addr: w.addr, v: w.formula || w.value, kind: "price", note: w.note, ow: w.overwrite, ns: !!w.interp })),
        ...j.labels.map((l) => ({ addr: l.addr, v: l.text, kind: "label", ow: l.overwrite }))];
      const rs = cells.map((c) => { const r = sh.getRange(c.addr); r.load("formulas,values,numberFormat,format/font/color,format/font/bold,format/font/name,format/font/size,format/horizontalAlignment,format/wrapText"); return r; });
      await ctx.sync();
      rs.forEach((r, i) => {
        const c = cells[i];
        if (r.formulas[0][0] !== "" && r.formulas[0][0] !== null && !c.ow) { skipped.push(j.sheet + "!" + c.addr); return; }   // ô đã có dữ liệu: không ghi đè (trừ báo giá cập nhật)
        const f = r.format.font;
        undo.push({ sheet: j.sheet, addr: c.addr, f: r.formulas[0][0], nf: r.numberFormat[0][0], color: f.color, bold: f.bold, name: f.name, size: f.size, h: r.format.horizontalAlignment, wrap: r.format.wrapText });
        if (c.kind === "price") { r.formulas = [[c.v]]; r.numberFormat = [[S.nplan.numfmt || "#,##0"]]; }
        else r.values = [[c.v]];
        f.name = "Arial"; f.size = 10;
        f.color = c.kind === "label" ? "#0000FF" : (c.ns ? "#FF0000" : "#000000");   // ô nội suy cáp: chữ đỏ
        f.bold = c.kind === "label";
        r.format.horizontalAlignment = "Right";
        if (c.kind === "label") r.format.wrapText = false;   // nhãn 1 dòng, không đụng viền (theo skill điền giá gốc (chat Claude))
        if (c.note) { try { ctx.workbook.comments.add(`'${j.sheet}'!${c.addr}`, c.note); } catch (e) { /* Excel cũ: bỏ ghi chú */ } }
      });
      await ctx.sync();
    }
  });
  S.nundo = undo;
  $("n-undo").disabled = false;
  status(`Đã điền ${undo.length} ô.` + (skipped.length ? ` Bỏ qua ${skipped.length} ô đã có dữ liệu: ${skipped.slice(0, 5).join(", ")}${skipped.length > 5 ? "…" : ""}` : "")
    + " Tiếp theo: \"Xem trước\" ở phần Chọn giá để cập nhật MAT rate.", "ok");
});

$("n-undo").onclick = () => guard("Đang hoàn tác…", async () => {
  if (!S.nundo) return;
  await Excel.run(async (ctx) => {
    for (const u of S.nundo) {
      const r = ctx.workbook.worksheets.getItem(u.sheet).getRange(u.addr), f = r.format.font;
      r.formulas = [[u.f]];
      if (u.nf) r.numberFormat = [[u.nf]];
      if (u.color) f.color = u.color;
      if (u.bold !== null && u.bold !== undefined) f.bold = u.bold;
      if (u.name) f.name = u.name;
      if (u.size) f.size = u.size;
      if (u.h) r.format.horizontalAlignment = u.h;
      if (u.wrap !== null && u.wrap !== undefined) r.format.wrapText = u.wrap;
    }
    await ctx.sync();
  });
  status(`Đã hoàn tác ${S.nundo.length} ô (ghi chú hãng nếu có cần xóa tay).`, "ok");
  S.nundo = null;
  $("n-undo").disabled = true;
});

// ---------------- Chuyển phần còn lại cho Claude for Excel (bảng do dien_ncc.handoff lập – không có quy tắc ở đây)
const HSHEET = "TPM_CHO_CLAUDE";
$("n-handoff").onclick = () => guard("Đang lập danh sách cho Claude…", async () => {
  if (!S.inExcel) throw new Error("Chức năng này chạy trên file đang mở trong Excel");
  if (!S.nplan || !S.nshown) throw new Error("Bấm \"Khớp báo giá\" trước");
  const skipped = [];
  S.nshown.forEach((p, si) => p.writes.forEach((w, wi) => {
    const cb = $("n-detail").querySelector(`input[data-si="${si}"][data-wi="${wi}"]`);
    if (cb && !cb.checked) skipped.push(`${p.sheet}!${w.addr}`);
  }));
  const H = await py("handoff", { plan: S.nplan, skipped, ncc: $("n-ncc").value.trim(), date: $("n-date").value.trim(),
    quote_name: S.qfile ? S.qfile.name : "" });
  if (!H.count) return status("Không còn việc nào cho Claude – mọi hạng mục đã khớp.", "ok");
  await Excel.run(async (ctx) => {
    let ws = ctx.workbook.worksheets.getItemOrNullObject(H.sheet);
    await ctx.sync();
    if (ws.isNullObject) ws = ctx.workbook.worksheets.add(H.sheet);
    else ws.getRange().clear();                              // sheet riêng của add-in: ghi lại từ đầu
    const data = [H.head, ...H.rows.map((r) => r.map((v) => (v === null || v === undefined ? "" : v)))];
    const rg = ws.getRangeByIndexes(0, 0, data.length, H.head.length);
    rg.values = data;
    const hd = ws.getRangeByIndexes(0, 0, 1, H.head.length);
    hd.format.font.bold = true;
    hd.format.fill.color = "#F4E06E";
    ws.freezePanes.freezeRows(1);
    rg.format.autofitColumns();
    ws.getRange("E:F").format.columnWidth = 260;
    ws.getRange("E:F").format.wrapText = true;
    ws.activate();
    await ctx.sync();
  });
  $("n-prompt").value = H.prompt;
  $("n-hbox").classList.remove("hidden");
  const ok = await copyText(H.prompt);
  $("n-hmsg").textContent = ok
    ? `Đã ghi ${H.count} việc vào sheet ${H.sheet} và ĐÃ CHÉP câu lệnh – dán (Ctrl+V) vào ô chat Claude for Excel, kéo file báo giá vào.`
    : `Đã ghi ${H.count} việc vào sheet ${H.sheet}. Excel chặn tự chép – bấm "Chép lại câu lệnh" rồi dán vào Claude for Excel.`;
  status(ok ? `Đã ghi ${H.count} việc vào ${H.sheet}, câu lệnh đã chép – dán sang Claude for Excel.`
            : `Đã ghi ${H.count} việc vào ${H.sheet} – bấm "Chép lại câu lệnh".`, ok ? "ok" : "");
});

// chép chữ vào clipboard; trả false nếu WebView chặn (không giả vờ đã chép)
async function copyText(text) {
  try { await navigator.clipboard.writeText(text); return true; } catch (e) { /* thử cách cũ */ }
  const t = document.createElement("textarea");
  t.value = text; t.setAttribute("readonly", ""); t.style.cssText = "position:fixed;left:-9999px;top:0";
  document.body.appendChild(t); t.select();
  let ok = false;
  try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
  t.remove();
  return ok;
}

$("n-copy").onclick = async () => {
  const ok = await copyText($("n-prompt").value);
  if (ok) status("Đã chép câu lệnh – dán vào ô chat của Claude for Excel.", "ok");
  else { $("n-hbox").querySelector("details").open = true; $("n-prompt").select(); status("Không chép tự động được – câu lệnh đã bôi đen, bấm Ctrl+C.", "bad"); }
};

$("n-clean").onclick = () => guard("Đang dọn…", async () => {
  if (!S.inExcel) throw new Error("Chức năng này chạy trên file đang mở trong Excel");
  if (!(await ask(`Xóa sheet ${HSHEET} (sheet tạm của add-in cho Claude)? Các sheet khác không bị đụng tới.`, "Xóa sheet"))) return status("Đã hủy.", "");
  await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(HSHEET);
    await ctx.sync();
    if (!ws.isNullObject) ws.delete();
    await ctx.sync();
  });
  $("n-hbox").classList.add("hidden");
  status(`Đã xóa sheet ${HSHEET}.`, "ok");
});

// ================================================================ GỬI GIÁ (quy tắc ở gui_gia.py – ở đây chỉ hiển thị / mở file)
const SG = { bytes: null, name: "", rep: null, out: null };
async function guiCheck(bytes, name) {
  SG.bytes = bytes; SG.name = name; SG.out = null;
  $("s-fileinfo").textContent = `${name} · ${(bytes.length / 1048576).toFixed(1)} MB`;
  SG.rep = await py("gui_check", { bytes, name });
  renderGui();
}
$("s-check").onclick = () => guard("Đang đọc file đang mở…", async () => {
  if (!S.inExcel) throw new Error("Chức năng này chỉ có khi chạy trong Excel – dùng \"Chọn file…\"");
  const url = Office.context.document.url || "BOQ.xlsx";
  await guiCheck(await openFileBytes(), url.split(/[\\/]/).pop());
});
$("s-file").onchange = (e) => {
  const f = e.target.files[0];
  if (!f) return;
  guard("Đang đọc file…", async () => guiCheck(new Uint8Array(await f.arrayBuffer()), f.name));
  e.target.value = "";
};

function cellLinks(list, fmt) {
  return `<ul class="glist">${list.map((x) => {
    const a = typeof x === "string" ? x : x.addr, [s, c] = a.split("!");
    return `<li class="it" data-s="${esc(s)}" data-a="${esc(c)}"><b>${esc(a)}</b> ${fmt ? esc(fmt(x)) : ""}</li>`;
  }).join("")}</ul>`;
}
function more(n, shown) { return n > shown ? `<div class="muted">… và ${n - shown} ô khác</div>` : ""; }
function block(title, state, body, open = false) {
  const ic = { ok: "✔", warn: "!", bad: "✕", info: "i" }[state];
  return `<details class="gblock ${state}"${open ? " open" : ""}><summary><span class="gi">${ic}</span>${title}</summary><div>${body}</div></details>`;
}

function renderGui() {
  const R = SG.rep, F = R.factors;
  const num = (v) => (typeof v === "number" ? (Math.abs(v) < 100 ? +v.toFixed(5) : Math.round(v).toLocaleString("vi-VN")) : esc(v ?? "—"));
  let h = "";
  // 1) hệ số
  const facBad = F.flags.length + R.w_bad_count + R.rowfac_bad_count;
  let fb = F.index.length
    ? `<table class="gtab"><tr><th>Hệ số</th><th>Giá trị</th><th>Ô</th></tr>${F.index.map((x) =>
      `<tr><td>${esc(x.label)}</td><td><b>${num(x.value)}</b></td><td class="muted">${esc(x.cell)}${x.formula ? " " + esc(x.formula) : ""}</td></tr>`).join("")}</table>`
    : `<div class="hint bad">Không thấy hàng hệ số trên sheet INDEX.</div>`;
  fb += `<div>Hệ số WEC đang chọn (W - HS): <b>${esc(F.hs ?? "—")}</b> → tên file "HS ${esc(F.hs ?? "?")}"</div>`;
  if (F.codes.length) fb += `<div class="muted">Hệ số theo mã (cột FACTOR trên INDEX): ${F.codes.map((c) => `${esc(c.expr)} × ${c.count}`).join(" · ")}</div>`;
  if (F.flags.length) fb += `<div class="hint bad">Mã có hệ số trống/0/lỗi:</div>` + cellLinks(F.flags.map((t) => t.split(": ")[0]), null);
  if (R.w_bad_count) fb += `<div class="hint bad">${R.w_bad_count} ô đơn giá KHÔNG nhân ô W Rate của sheet:</div>` + cellLinks(R.w_bad, (x) => x.formula) + more(R.w_bad_count, R.w_bad.length);
  if (R.rowfac_bad_count) fb += `<div class="hint bad">${R.rowfac_bad_count} dòng có giá nhưng hệ số dòng trống/0/lỗi:</div>` + cellLinks(R.rowfac_bad, (x) => String(x.value ?? "trống")) + more(R.rowfac_bad_count, R.rowfac_bad.length);
  fb += `<label class="check"><input type="checkbox" id="s-okfac"> Tôi đã kiểm tra hệ số – đúng, dùng để gửi</label>`;
  h += block(`Hệ số${facBad ? ` – ${facBad} chỗ cần xem` : ""}`, facBad ? "warn" : "info", fb, true);
  // lỗi công thức
  let eb = R.errors_count ? cellLinks(R.errors, (x) => `${x.value} ← ${x.formula}`) + more(R.errors_count, R.errors.length) : "Không có ô lỗi (#REF!, #N/A, #VALUE!…) trong vùng in.";
  if (R.zero_head.length) eb += `<div class="hint">Ô tiêu đề là công thức đang hiện 0 (thường trỏ ô trống) – gõ lại chữ nếu cần:</div>` + cellLinks(R.zero_head, (x) => x.formula);
  if (R.nocache) eb += `<div class="hint bad">${R.nocache} ô đơn giá chưa có giá trị đã tính – mở file trong Excel, bấm Lưu (Ctrl+S) rồi Kiểm tra lại.</div>`;
  h += block(`Lỗi công thức: ${R.errors_count}`, R.errors_count || R.nocache ? "bad" : R.zero_head.length ? "warn" : "ok", eb, !!R.errors_count);
  // 2) ROUND
  let rb = `<div>${R.round_ok.toLocaleString("vi-VN")} ô đơn giá Vật tư/Nhân công là =ROUND(…,0).</div>`;
  if (R.round_bad_count) rb += `<div class="hint bad">${R.round_bad_count} ô CHƯA ROUND – sửa trong file, Lưu, rồi Kiểm tra lại:</div>` + cellLinks(R.round_bad, (x) => `${x.kind}: ${x.formula}`) + more(R.round_bad_count, R.round_bad.length);
  if (R.empty_count) rb += `<div class="muted">${R.empty_count} dòng có khối lượng nhưng chưa có đơn giá (để trống khi gửi).</div>` + `<details><summary>Xem</summary>${cellLinks(R.empty_price)}${more(R.empty_count, R.empty_price.length)}</details>`;
  h += block(`Đơn giá ROUND: ${R.round_bad_count ? R.round_bad_count + " ô chưa ROUND" : "đủ"}`, R.round_bad_count ? "bad" : "ok", rb, !!R.round_bad_count);
  // 5) màu
  let cb = R.fill_count ? `<div>${R.fill_count} ô màu nền khác phần còn lại của hàng (tô đánh dấu) → đưa về màu chung:</div>`
    + cellLinks(R.fills, (x) => `${x.old} → ${x.new === "none" ? "không màu" : x.new}${x.note ? " · có ghi chú" : ""}`) + more(R.fill_count, R.fills.length)
    : "Màu nền đồng bộ.";
  h += block(`Màu nền bất thường: ${R.fill_count}`, R.fill_count ? "warn" : "ok", cb);
  // 4) ngoài vùng in
  let ob = R.outside.length ? `<table class="gtab"><tr><th>Sheet</th><th>Ô bên phải</th><th>Ô bên dưới</th><th>Ghi chú</th></tr>${R.outside.map((o) =>
    `<tr><td>${esc(o.sheet)}</td><td>${o.right ? o.right + " (" + esc(o.cols) + ")" : "—"}</td><td>${o.below || "—"}</td><td>${o.comments || "—"}</td></tr>`).join("")}</table>` : "Không có gì ngoài vùng in.";
  if (R.no_pa.length) ob += `<div class="hint">Sheet chưa đặt vùng in – giữ nguyên, không xóa gì: ${R.no_pa.map(esc).join(", ")}</div>`;
  if (R.ext_refs_count) ob += `<div class="muted">${R.ext_refs_count} công thức trong vùng in trỏ ra ngoài vùng in / sheet sẽ xóa → chuyển thành số:</div>` + cellLinks(R.ext_refs, (x) => `${x.formula} (${x.why})`) + more(R.ext_refs_count, R.ext_refs.length);
  if (R.names_del.length) ob += `<div class="muted">${R.names_del.length} name lỗi/trỏ sheet sẽ xóa → xóa.</div>`;
  h += block(`Ngoài vùng in: ${R.outside.reduce((a, o) => a + o.right + o.below, 0).toLocaleString("vi-VN")} ô`, "info", ob);
  $("s-report").innerHTML = `<div class="muted">Kiểm tra theo bản đã Lưu · ${R.sheets.length} sheet có vùng in · ${R.sheets.filter((s) => s.price).length} sheet có khung giá</div>` + h;
  $("s-report").querySelectorAll(".it").forEach((el) => el.onclick = () => S.inExcel && goTo(el.dataset.s, el.dataset.a));
  $("s-result").classList.remove("hidden");
  // tùy chọn bước 2
  $("s-opts").innerHTML = (R.work_sheets.length ? `<div class="sub">Xóa sheet làm việc</div>` + R.work_sheets.map((n) =>
    `<label class="check"><input type="checkbox" class="s-del" value="${esc(n)}" checked> ${esc(n)}</label>`).join("") : "")
    + `<div class="sub">Tùy chọn</div>`
    + `<label class="check"><input type="checkbox" id="s-fills" checked> Làm sạch màu nền (${R.fill_count} ô)</label>`
    + `<label class="check"><input type="checkbox" id="s-keepnote"> Giữ màu ô có ghi chú (đánh dấu sửa đổi cho CĐT)</label>`
    + `<label class="check"><input type="checkbox" id="s-delcm"> Xóa cả ghi chú TRONG vùng in (${R.comments_in_count} ghi chú)</label>`;
  $("s-name").value = R.file_name;
  $("s-step2").classList.remove("hidden");
  $("s-done").classList.add("hidden");
  const gate = () => { $("s-final").disabled = !(R.ready && $("s-okfac").checked); };
  $("s-okfac").onchange = gate; gate();
  status(R.ready ? "Đã kiểm tra – xem từng mục, xác nhận hệ số rồi bấm \"Tạo file gửi\"." : "Còn ô đơn giá chưa ROUND – sửa, Lưu rồi Kiểm tra lại.", R.ready ? "ok" : "bad");
}

$("s-final").onclick = () => guard("Đang tạo file gửi…", async () => {
  if (!SG.rep || !SG.rep.ready) throw new Error("Bấm Kiểm tra trước (và sửa hết ô chưa ROUND)");
  if (!$("s-okfac").checked) throw new Error("Xác nhận đã kiểm tra hệ số trước");
  const opts = { delete_sheets: [...document.querySelectorAll(".s-del:checked")].map((x) => x.value),
    clean_fills: $("s-fills").checked, keep_noted_fills: $("s-keepnote").checked, del_comments_in: $("s-delcm").checked };
  const r = await py("gui_final", { bytes: SG.bytes, name: SG.name, opts });
  SG.out = { bytes: r.bytes, name: ($("s-name").value || r.report.file_name).trim() };
  const d = r.report, L = d.left;
  $("s-donemsg").innerHTML = `<div class="hint ${L.bad_count ? "bad" : ""}">✔ Đã tạo file gửi (chưa lưu): ${d.values.toLocaleString("vi-VN")} ô đơn giá thành số chết`
    + (d.ext_values ? `, ${d.ext_values} công thức trỏ ra ngoài thành số` : "") + `, xóa sheet ${d.sheets_deleted.map(esc).join(", ") || "—"}, `
    + `${d.cells_removed.toLocaleString("vi-VN")} ô ngoài vùng in, ${d.fills} ô màu, ${d.names_deleted.length} name lỗi.`
    + (L.bad_count ? `<br>Còn ${L.bad_count} công thức lỗi/trỏ ra ngoài – sửa trong file gửi:` : "<br>Soát lại file gửi: không còn công thức trỏ ra ngoài vùng in.") + `</div>`
    + (L.bad_count ? `<ul class="glist">${L.bad.map((t) => `<li>${esc(t)}</li>`).join("")}</ul>` : "")
    + `<div>Bấm <b>Mở file gửi trong Excel</b> → Lưu (Ctrl+S) với tên <b>${esc(SG.out.name)}</b> (đã có nút chép tên).</div>`;
  $("s-done").classList.remove("hidden");
  status("✔ Đã tạo file gửi – mở trong Excel rồi Lưu với tên gợi ý.", "ok");
});
$("s-open").onclick = () => guard("Đang mở file gửi…", async () => {
  if (!SG.out) throw new Error("Bấm \"Tạo file gửi\" trước");
  if (!S.inExcel) throw new Error("Chỉ mở được khi chạy trong Excel – dùng \"Tải file về\"");
  await copyText(SG.out.name);
  await Excel.createWorkbook(b64(SG.out.bytes));
  status(`Đã mở file gửi (chưa lưu) – bấm Lưu, dán tên: ${SG.out.name}`, "ok");
});
$("s-name").oninput = () => { if (SG.out) SG.out.name = $("s-name").value.trim(); };
$("s-copyname").onclick = async () => {
  const n = $("s-name").value.trim();
  status((await copyText(n)) ? "Đã chép tên file: " + n : "Không chép được – bôi đen ô tên file rồi Ctrl+C.", "ok");
};
$("s-download").onclick = () => {
  if (!SG.out) return status("Bấm \"Tạo file gửi\" trước.", "bad");
  const blob = new Blob([SG.out.bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: SG.out.name });
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
};

// ---------------------------------------------------------------- khởi động
function warmUp() { py("init").then((i) => status(`Sẵn sàng (Python ${i.openpyxl ? "OK" : ""}, ${i.codes} mã INDEX).`, "ok")).catch((e) => status("Không khởi động được bộ chạy Python: " + e.message + " – kiểm tra kết nối mạng rồi mở lại add-in.", "bad")); }
// Mở pane đủ rộng để xem trọn bố cục (TaskPaneApi 1.1: Windows/Mac cho tới 50% cửa sổ Excel, web 350–500px;
// giá trị ngoài khoảng bị bỏ qua -> thử từ rộng tới hẹp). Người dùng kéo hẹp lại thì giữ ý họ trong phiên đó.
async function widenPane() {
  try {
    const tp = Office.extensionLifeCycle && Office.extensionLifeCycle.taskpane;
    if (!tp || !tp.setWidth || !Office.context.requirements.isSetSupported("TaskPaneApi", "1.1")) return;
    // ~1/4 màn hình (khoảng 460px): đủ xem trọn bố cục mà không chiếm chỗ làm việc trên bảng tính (chốt 15.12.2026 – 660px quá rộng)
    const target = Math.max(400, Math.min(460, Math.round((window.screen.availWidth || 1600) * 0.26)));
    // 1.0.23 đã đặt 660px và Excel nhớ bề rộng đó -> thu về một lần; sau đó tôn trọng bề rộng người dùng tự kéo
    let fixed = false; try { fixed = localStorage.getItem("tpm_w_fix") === "1"; localStorage.setItem("tpm_w_fix", "1"); } catch { fixed = true; }
    if (!fixed && window.innerWidth > target + 60) { try { await tp.setWidth(target); } catch { /* bỏ qua */ } return; }
    if (window.innerWidth >= target - 20) return;
    for (const w of [target, 420, 400]) {
      if (w <= window.innerWidth) break;
      try { await tp.setWidth(w); } catch { /* ngoài khoảng cho phép */ }
      await new Promise((r) => setTimeout(r, 250));
      if (window.innerWidth >= w - 40) break;
    }
  } catch { /* Excel cũ không hỗ trợ: bố cục vẫn co giãn theo pane */ }
}
if (window.Office) Office.onReady((info) => { S.inExcel = info.host === Office.HostType.Excel; if (S.inExcel) widenPane(); warmUp(); });
else warmUp();
// Chế độ gỡ lỗi khi xem ngoài Excel (?debug): cho phép nạp file mẫu bằng script
if (location.search.includes("debug")) window.__tpm = { S, loadBoq, py, renderPlan, renderNcc };
