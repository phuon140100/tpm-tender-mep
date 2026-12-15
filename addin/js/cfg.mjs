// Ghép câu trả lời của người dùng (Bước 2 của skill khung-boq) thành cfg.json cho build_pricing.py.
// Dùng chung cho giao diện add-in và bộ kiểm thử.

export const SYSTEMS = [
  ["E", "Điện"], ["ELV", "Điện nhẹ"], ["P", "Cấp thoát nước"], ["F", "PCCC"], ["MVAC", "Điều hòa - thông gió"], ["EQ", "Phần thiết bị"], ["AUTO", "Nhiều hệ (tự nhận)"], ["PART", "Chỉ mục MEP"],
];
export const FACTOR_LABELS = {
  W_RATE: "W Rate|hệ số chung", W_PRELIM: "W-PRELIM|chi phí chung", NTP: "NTP|thầu phụ mua", WEC: "WEC|WEC mua", PRE: "PRE|Subc_prelim, NC",
};
// Gợi ý xóa (người dùng đã xóa ở dự án 2664) – CHỈ là gợi ý, không bao giờ tự chọn.
export const DELETE_HINT = /kien truc va hoan thien|cong tac id|giao thong/;

// Cột bắt buộc để dựng khung (khớp FRAME_KEYS của inventory.py) + tên hiển thị
export const FRAME_KEYS = ["qty", "mat", "lab", "tot", "amt"];
export const COL_LABELS = { qty: "Khối lượng", mat: "Đơn giá Vật tư", lab: "Đơn giá Nhân công", tot: "Đơn giá Tổng", amt: "Thành tiền" };
const COL_RX = /^[A-Z]{1,3}$/;

/** Cột của sheet sau khi gộp phần người dùng tự chọn (roles[sheet].cols) vào kết quả quét. */
export function effectiveCols(s, r) {
  const c = Object.assign({}, s.cols || {});
  for (const [k, v] of Object.entries((r && r.cols) || {})) {
    const x = String(v || "").trim().toUpperCase();
    if (COL_RX.test(x)) c[k] = x; else if (!x) delete c[k];
  }
  return c;
}
export function missingCols(s, r) {
  const c = effectiveCols(s, r);
  return FRAME_KEYS.filter((k) => !c[k]);
}
export function isFrameable(s, r) {
  return !!(s.cols && s.cols.unit) && missingCols(s, r).length === 0;
}

export function fold(s) {
  return String(s ?? "").toLowerCase().replace(/đ/g, "d").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ").trim();
}

/** Vai trò mặc định của từng sheet theo kết quả quét (KHÔNG BAO GIỜ mặc định là xóa). */
export function defaultRoles(scan) {
  const roles = {};
  for (const s of scan.sheets) {
    if (s.kind === "MEP" && isFrameable(s)) roles[s.sheet] = { role: "MEP", code: s.system };
    else if (s.kind === "LAN_MEP" && s.system === "PART" && isFrameable(s)) roles[s.sheet] = { role: "MEP", code: "PART" };   // có mục MEP bên trong
    else if (s.kind === "TONG_HOP") roles[s.sheet] = { role: "SUMMARY" };
    else roles[s.sheet] = { role: "KEEP" };
  }
  return roles;
}

/**
 * @param scan  kết quả inventory.scan()
 * @param a     câu trả lời: {project_name, revision_label, prev_label, factors, head_office, gfa_m2, rate_sheet (true|false – BẮT BUỘC),
 *              clean_names, index_position, suppliers, roles: {sheet: {role: MEP|MEP_NOCODE|SUMMARY|KEEP|DELETE, code, force_code}}}
 * @returns {{cfg?:object, errors:string[], warnings:string[]}}
 */
export function makeCfg(scan, a) {
  const errors = [], warnings = [];
  if (a.rate_sheet !== true && a.rate_sheet !== false) errors.push("Chưa trả lời câu bắt buộc: Dự án có cần sheet RATE không?");
  const base = scan.cfg;
  const cfg = JSON.parse(JSON.stringify(base));
  for (const k of Object.keys(cfg)) if (k.startsWith("_")) delete cfg[k];
  cfg.project_name = (a.project_name || "").trim() || "DỰ ÁN";
  cfg.revision_label = (a.revision_label || "").trim() || "R1";
  cfg.prev_label = (a.prev_label || "").trim() || "LẦN NỘP TRƯỚC";
  cfg.factors = Object.assign({}, base.factors, a.factors || {});
  for (const [k, v] of Object.entries(cfg.factors)) {
    const n = Number(v);
    if (!isFinite(n) || n <= 0) errors.push(`Hệ số ${k} không hợp lệ: ${v}`);
    cfg.factors[k] = n;
  }
  cfg.head_office = a.head_office != null && a.head_office !== "" ? Number(a.head_office) : base.head_office;
  cfg.gfa_m2 = a.gfa_m2 ? Number(a.gfa_m2) : null;
  cfg.rate_sheet = a.rate_sheet === true;
  cfg.clean_names = a.clean_names || "broken";
  cfg.index_position = a.index_position || "end";
  cfg.suppliers = a.suppliers || {};
  cfg.mep_sheets = {}; cfg.summary_sheets = []; cfg.delete_sheets = []; cfg.no_autocode_sheets = []; cfg.force_code = {};
  const info = Object.fromEntries(scan.sheets.map(s => [s.sheet, s]));
  for (const [name, r] of Object.entries(a.roles || {})) {
    const s = info[name];
    if (!s) continue;
    if (r.role === "MEP" || r.role === "MEP_NOCODE") {
      if (!isFrameable(s, r)) {
        const miss = missingCols(s, r).map((k) => COL_LABELS[k]).join(", ");
        errors.push(`Sheet "${name}": chưa xác định được cột ${miss} – bấm ▸ ở sheet này (bước 3) và gõ chữ cái cột.`);
        continue;
      }
      if (r.cols && Object.keys(r.cols).length) {          // người dùng tự chọn cột -> ghi đè bố cục quét được
        const c = effectiveCols(s, r), old = cfg.layout.sheet_cols[name] || {};
        const nc = Object.assign({}, old, c);
        if (!c.note && (!old.note || old.amt !== c.amt)) {  // cột ghi chú mặc định = cột ngay sau Thành tiền
          const n = c.amt.split("").reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) + 1;
          let s2 = "", x = n; while (x > 0) { const m = (x - 1) % 26; s2 = String.fromCharCode(65 + m) + s2; x = Math.floor((x - 1) / 26); }
          nc.note = s2;
        }
        cfg.layout.sheet_cols[name] = nc;
        if (s.first_data_row) cfg.layout.sheet_first[name] = s.first_data_row;
        if (s.header_row) cfg.layout.sheet_header[name] = s.header_row;
      }
      const code = r.role === "MEP_NOCODE" ? (r.code && r.code !== "MIX" ? r.code : "MIX") : r.code;
      if (!code) { errors.push(`Sheet "${name}": chưa chọn mã hệ.`); continue; }
      cfg.mep_sheets[name] = code;
      if (r.role === "MEP_NOCODE" || code === "MIX") cfg.no_autocode_sheets.push(name);
      if (r.force_code && String(r.force_code).trim()) cfg.force_code[name] = String(r.force_code).trim().toUpperCase().replace(/\s+/g, "");
    } else if (r.role === "SUMMARY") cfg.summary_sheets.push(name);
    else if (r.role === "DELETE") cfg.delete_sheets.push(name);
  }
  if (!Object.keys(cfg.mep_sheets).length) {
    // nói rõ sheet nào gần dựng được và thiếu cột gì (trước 15.12.2026 chỉ báo chung chung)
    const near = scan.sheets.filter((s) => s.cols && s.cols.unit && !isFrameable(s, (a.roles || {})[s.sheet]));
    errors.push("Chưa có sheet MEP nào để dựng khung." + (near.length ? " " + near.map((s) =>
      `Sheet "${s.sheet}" thiếu cột ${missingCols(s, (a.roles || {})[s.sheet]).map((k) => COL_LABELS[k]).join(", ")} – bấm ▸ ở sheet này (bước 3), gõ chữ cái cột rồi chọn "Dựng khung".`).join(" ") : ""));
  }
  if (cfg.no_autocode_sheets.length)
    warnings.push(`Sheet không tự gán mã (${cfg.no_autocode_sheets.join(", ")}): dòng chưa có mã sẽ báo #N/A và lan lên INDEX/BẢNG TỔNG HỢP cho tới khi bạn gán mã.`);
  if (cfg.delete_sheets.length)
    warnings.push(`Sẽ XÓA ${cfg.delete_sheets.length} sheet: ${cfg.delete_sheets.join(", ")}. Dòng tổng hợp trỏ tới sheet bị xóa giữ tiêu đề, để trống số tiền.`);
  return { cfg: errors.length ? null : cfg, errors, warnings };
}

export function outputName(fileName, cfg) {
  const base = String(fileName || "BOQ").replace(/\.xls[xm]?$/i, "").replace(/[\\/:*?"<>|]+/g, "_").trim().slice(0, 80);
  return `${base}_LAMGIA_MEP_${String(cfg.revision_label || "R1").replace(/[^\w.-]+/g, "")}.xlsx`;
}
