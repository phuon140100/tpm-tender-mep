// Giao diện add-in TPM Tender MEP. Logic nghiệp vụ KHÔNG nằm ở đây: mọi quy tắc nằm trong file .py của skill
// (khung-boq: build_pricing.py…, điền-giá: chon_gia.py) chạy qua worker.mjs. File này chỉ hỏi – hiển thị – đọc/ghi Excel.
// ?v=<VERSION> truyền xuống mọi module con (cfg, worker, pyrt) để không dùng bản cũ trong bộ nhớ đệm
const QV = new URL(import.meta.url).search;
const { SYSTEMS, FACTOR_LABELS, DELETE_HINT, fold, defaultRoles, makeCfg, outputName } = await import("./cfg.mjs" + QV);

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const S = { scan: null, bytes: null, fileName: "", roles: {}, result: null, plan: null, undo: null, inExcel: false };

// ---------------------------------------------------------------- trạng thái / worker
// Thông báo NỔI ở đáy pane (không che tiêu đề/tab – lỗi 15.12.2026): đang chạy -> giữ tới khi xong;
// xong/thông tin -> tự ẩn sau vài giây; lỗi -> giữ tới khi bấm vào để tắt.
let statusTimer = null;
function status(msg, kind = "") {
  const el = $("status");
  clearTimeout(statusTimer);
  if (!msg) return el.classList.add("hidden");
  el.className = "status " + kind;
  el.innerHTML = (kind === "busy" ? '<span class="spin"></span>' : "") + esc(msg) + (kind === "bad" ? ' <span class="x">✕</span>' : "");
  if (kind !== "busy" && kind !== "bad") statusTimer = setTimeout(() => el.classList.add("hidden"), Math.min(9000, 4000 + msg.length * 30));
}
document.getElementById("status").onclick = () => { if (!document.getElementById("status").className.includes("busy")) status(""); };
const worker = new Worker(new URL("./worker.mjs" + QV, import.meta.url), { type: "module" });
let seq = 0;
const waiting = new Map();
worker.onmessage = (ev) => {
  const m = ev.data;
  if (m.type === "log") return status(m.msg, "busy");
  const w = waiting.get(m.id);
  if (!w) return;
  waiting.delete(m.id);
  m.ok ? w.res(m.result) : w.rej(new Error(m.error));
};
function py(cmd, args, transfer = []) {
  return new Promise((res, rej) => {
    const id = ++seq;
    waiting.set(id, { res, rej });
    worker.postMessage({ id, cmd, args }, transfer);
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
async function guard(label, fn) {
  try { status(label, "busy"); await fn(); }
  catch (e) { console.error(e); status("Lỗi: " + (e.message || e), "bad"); }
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
  S.bytes = bytes; S.fileName = name; S.result = null; S.fromOpen = fromOpen;   // fromOpen: được phép ghi khung thẳng vào file đang mở
  $("k-fileinfo").innerHTML = `Đang dùng: <b>${esc(name)}</b> (${(bytes.length / 1048576).toFixed(1)} MB)`;
  ["k-result"].forEach((id) => $(id).classList.add("hidden"));
  status("Đang quét file (phân loại sheet, nhận cột)…", "busy");
  S.scan = await py("scan", { bytes: bytes.slice() });
  S.roles = defaultRoles(S.scan);
  renderFactors();
  renderSheets();
  // Mỗi file là một lần hỏi mới: tên dự án theo file vừa nạp, câu "có tạo sheet RATE" BỎ CHỌN để buộc trả lời lại
  // (lỗi 14.12.2026: đổi file trong cùng pane vẫn giữ tên dự án + câu RATE của file trước)
  $("k-project").value = name.replace(/\.xls[xm]?$/i, "").slice(0, 60);
  document.querySelectorAll('input[name="k-rate"]').forEach((r) => { r.checked = false; });
  ["k-step2", "k-step3", "k-step4"].forEach((id) => $(id).classList.remove("hidden"));
  const n = S.scan.sheets.length, mep = S.scan.sheets.filter((s) => s.kind === "MEP").length;
  status(`Đã quét ${n} sheet: ${mep} sheet MEP. Kiểm tra bước 2–4 rồi bấm "Dựng khung".`, "ok");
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
  $("k-factors").innerHTML = Object.entries(f).map(([k, v]) =>
    `<label class="fac">${lab(FACTOR_LABELS[k] || k)}<input data-f="${k}" type="number" step="any" value="${v}" ${custom ? "" : "disabled"}></label>`).join("")
    + `<label class="fac">${lab("Head Office|% chi phí VP")}<input id="k-ho" type="number" step="any" value="${(S.scan.cfg.head_office * 100).toFixed(1)}" ${custom ? "" : "disabled"}></label>`;
}
document.querySelectorAll('input[name="k-fac"]').forEach((r) => r.onchange = () => S.scan && renderFactors());

const ROLE_OPTS = [["MEP", "MEP – dựng khung"], ["MEP_NOCODE", "MEP – không tự gán mã"], ["SUMMARY", "Tổng hợp (thêm cột WEC)"], ["KEEP", "Giữ nguyên"], ["DELETE", "XÓA sheet"]];
function renderSheets() {
  const rows = S.scan.sheets.map((s, i) => {
    const r = S.roles[s.sheet] || { role: "KEEP" };
    const isMep = r.role === "MEP" || r.role === "MEP_NOCODE";
    const hint = DELETE_HINT.test(fold(s.title + " " + s.sheet)) ? ' <span class="tag" title="Đã từng xóa ở dự án trước">gợi ý xóa</span>' : "";
    const nf = !s.frameable && s.cols && s.cols.unit ? ' <span class="tag KHAC" title="Thiếu cột Vật tư/Nhân công/Tổng">khác bố cục</span>' : "";
    return `<tr class="${r.role === "DELETE" ? "del" : ""}${!s.frameable ? " nf" : ""}">
      <td><b>${esc(s.sheet)}</b><div class="muted">${esc((s.title || "").slice(0, 60))}</div>${s.reason ? `<div class="muted">có mục MEP: ${esc(s.reason)}</div>` : ""}</td>
      <td><span class="tag ${s.kind}">${s.kind}</span>${nf}${hint}</td>
      <td><select data-i="${i}" data-k="role">${ROLE_OPTS.map(([v, t]) => `<option value="${v}" ${v === r.role ? "selected" : ""} ${(v.startsWith("MEP") && !s.frameable) ? "disabled" : ""}>${t}</option>`).join("")}</select></td>
      <td>${isMep ? `<select data-i="${i}" data-k="code">${(r.role === "MEP_NOCODE" ? [["MIX", "Lẫn MEP (MIX)"]] : []).concat(SYSTEMS).map(([v, t]) => `<option value="${v}" ${v === (r.code || (r.role === "MEP_NOCODE" ? "MIX" : s.system)) ? "selected" : ""}>${v} · ${t}</option>`).join("")}</select>
        <input data-i="${i}" data-k="force_code" placeholder="Mã chung (VD WTS)" title="Gán 1 mã cho mọi dòng của sheet (XLNT → WTS, Hồ bơi → SWIMMING)" value="${esc(r.force_code || "")}">` : ""}</td></tr>`;
  });
  $("k-sheets").innerHTML = `<tr><th>Sheet</th><th>Nhận dạng</th><th>Vai trò</th><th>Mã hệ</th></tr>` + rows.join("");
  $("k-sheets").querySelectorAll("select,input").forEach((el) => el.onchange = () => {
    const s = S.scan.sheets[+el.dataset.i], r = S.roles[s.sheet] = S.roles[s.sheet] || {};
    r[el.dataset.k] = el.value;
    if (el.dataset.k === "role") { if (r.role === "MEP") r.code = s.system || "E"; if (r.role === "MEP_NOCODE") r.code = "MIX"; renderSheets(); }
  });
  const mixed = S.scan.sheets.filter((s) => s.kind === "LAN_MEP" || s.kind === "KHAC");
  const kinds = S.scan.layout_kinds;
  const w = [];
  if (mixed.length) w.push(`Sheet lẫn MEP / chưa nhận ra hệ: <b>${mixed.map((s) => esc(s.sheet)).join(", ")}</b>. Nếu chọn "MEP – không tự gán mã": dòng chưa có mã sẽ báo #N/A và lan lên INDEX/BẢNG TỔNG HỢP cho tới khi bạn gán mã (tự gán ở sheet kiến trúc/cảnh quan từng cho kết quả sai: cây xanh → mã van, cửa ngăn cháy → ống gió).`);
  if (kinds > 1) w.push(`Các sheet MEP có ${kinds} kiểu bố cục cột khác nhau – mỗi sheet được dựng theo đúng cột của chính nó; hãy kiểm tra kỹ kết quả.`);
  $("k-sheetwarn").innerHTML = w.join("<br><br>");
  $("k-sheetwarn").classList.toggle("hidden", !w.length);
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
  status("Đang dựng khung… (file lớn có thể mất 30 giây – vài phút, Excel vẫn dùng được)", "busy");
  $("k-result").classList.add("hidden");                       // ẩn kết quả lần trước để không nhầm
  const btn = $("k-build"), label = btn.textContent, t0 = Date.now();
  btn.disabled = true;                                         // chống bấm nhiều lần; nút hiện tiến trình ngay tại chỗ bấm
  const tick = setInterval(() => { btn.innerHTML = `<span class="spin"></span>Đang dựng khung… ${Math.round((Date.now() - t0) / 1000)} giây`; }, 500);
  try {
    const r = await py("build", { bytes: S.bytes.slice(), cfg });
    S.result = { bytes: r.bytes, report: r.report, name: outputName(S.fileName, cfg), cfg };
    renderResult((Date.now() - t0) / 1000);
  } finally {
    clearInterval(tick);
    btn.disabled = false;
    btn.textContent = label;
  }
});

function renderResult(sec) {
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
    ${list("Dòng chưa gán mã", L.nocode)}${list("Cảnh báo", L.warn)}${list("Ghi chú CĐT ngoài form đã gỡ (lưu tại đây)", L.cdt_notes)}
    ${list("Tham chiếu tới sheet đã xóa (để trống)", L.deleted_ref)}${list("Mã mới chưa có trong thư viện", L.newcode)}`;
  $("k-log").textContent = (L.info || []).join("\n");
  $("k-result").classList.remove("hidden");
  $("k-result").scrollIntoView({ behavior: "smooth" });
  const inplace = S.inExcel && S.fromOpen;
  $("k-inplace").classList.toggle("hidden", !inplace);
  status("✔ DỰNG KHUNG XONG – chọn cách lấy kết quả ở mục Kết quả bên dưới.", "ok");
  // Hộp thông báo giữa pane: không thể bỏ sót việc đã chạy xong
  const msg = `✔ DỰNG KHUNG XONG (${sec.toFixed(0)} giây)\n\n${Object.keys(rp.sheets || {}).length} sheet MEP · ${t.items || 0} dòng hạng mục · ${pct}% đã gán mã` +
    (t.nocode ? `\n${t.nocode} dòng chưa gán mã (tô hồng).` : "") + "\n\nLấy kết quả bằng cách nào?";
  setTimeout(async () => {
    if (!S.inExcel) return;
    const go = await ask(msg, inplace ? "Ghi vào file đang mở" : "Mở thành file mới", inplace ? "Mở thành file mới" : "Để sau");
    if (go) return inplace ? $("k-inplace").click() : $("k-open").click();
    if (inplace) $("k-open").click();
  }, 50);
}

$("k-open").onclick = () => guard("Đang mở file kết quả…", async () => {
  if (!S.inExcel) throw new Error("Chỉ mở được khi chạy trong Excel – dùng \"Tải file về\"");
  await Excel.createWorkbook(b64(S.result.bytes));
  status(`Đã mở file kết quả (chưa lưu). Bấm Lưu và đặt tên: ${S.result.name}`, "ok");
});

// Ghi khung THẲNG vào file đang mở (như add-in cũ): thay toàn bộ sheet của workbook bằng sheet đã dựng khung.
// Chỉ khi khung được dựng từ "Dùng file đang mở". File trên ổ đĩa chỉ đổi khi người dùng bấm Lưu.
$("k-inplace").onclick = () => guard("Đang ghi khung vào file đang mở…", async () => {
  if (!S.inExcel || !S.fromOpen) throw new Error("Chỉ ghi vào file đang mở khi khung được dựng từ \"Dùng file đang mở\"");
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.13"))
    throw new Error("Excel này chưa hỗ trợ ghi trực tiếp (cần ExcelApi 1.13) – dùng \"Mở file kết quả trong Excel\"");
  if (!(await ask("GHI KHUNG VÀO FILE ĐANG MỞ\n\nToàn bộ sheet của file đang mở sẽ được thay bằng bản đã dựng khung (dựng từ bản đã LƯU gần nhất – thay đổi chưa lưu sẽ mất).\n\n" +
      "File trên ổ đĩa CHƯA đổi cho tới khi bạn bấm Lưu. Không ưng: đóng file và chọn KHÔNG LƯU.", "Ghi vào file", "Hủy"))) return status("Đã hủy.", "");
  const data = b64(S.result.bytes), names = (S.result.report && S.result.report.names) || [];
  await Excel.run(async (ctx) => {
    const wb = ctx.workbook, wss = wb.worksheets;
    wss.load("items/name,items/visibility");
    wb.names.load("items/name");
    await ctx.sync();
    const tmp = wss.add("__TPM_TAM__");
    tmp.activate();
    await ctx.sync();
    wss.items.forEach((w) => { if (w.visibility !== "Visible") w.visibility = "Visible"; });
    await ctx.sync();
    wss.items.forEach((w) => w.delete());
    wb.names.items.forEach((n) => n.delete());
    await ctx.sync();
    wb.insertWorksheetsFromBase64(data, { positionType: Excel.WorksheetPositionType.end });
    await ctx.sync();
    for (const [n, ref] of names) { try { wb.names.add(n, "=" + ref); await ctx.sync(); } catch (e) { console.warn("name", n, e); } }
    tmp.delete();
    const first = wss.getFirst();
    first.activate();
    await ctx.sync();
    // name (W_rate, NTP…) thêm SAU khi chèn sheet -> tính lại toàn bộ để công thức nhận name, hết #NAME?
    ctx.workbook.application.calculate(Excel.CalculationType.fullRebuild);
    await ctx.sync();
  });
  status("✔ Đã ghi khung vào file đang mở. Kiểm tra rồi bấm Lưu (Ctrl+S). Không ưng: đóng file, chọn Không lưu.", "ok");
});
$("k-download").onclick = () => {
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

// ---------------------------------------------------------------- khởi động
function warmUp() { py("init").then((i) => status(`Sẵn sàng (Python ${i.openpyxl ? "OK" : ""}, ${i.codes} mã INDEX).`, "ok")).catch((e) => status("Không khởi động được bộ chạy Python: " + e.message + " – kiểm tra kết nối mạng rồi mở lại add-in.", "bad")); }
if (window.Office) Office.onReady((info) => { S.inExcel = info.host === Office.HostType.Excel; warmUp(); });
else warmUp();
// Chế độ gỡ lỗi khi xem ngoài Excel (?debug): cho phép nạp file mẫu bằng script
if (location.search.includes("debug")) window.__tpm = { S, loadBoq, py, renderPlan };
