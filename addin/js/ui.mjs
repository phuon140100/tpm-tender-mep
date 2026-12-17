// Giao diện thuần (không quy tắc nghiệp vụ) – 17.12.2026, người dùng yêu cầu giao diện tối giản kiểu Apple:
//  - giao diện tối theo Excel (Office.context.officeTheme), ?dark / ?light để xem thử ngoài Excel
//  - dải "file đang mở" chung cho mọi tab
//  - thanh bước 1–4 của Tạo khung + nút "Dựng khung" luôn nằm ở đáy pane khi tới bước 4
//  - mục "Nâng cao" của Điền giá tự mở khi có ô đang dùng (không để giá trị ẩn mà người dùng quên)
const $ = (id) => document.getElementById(id);

// ---------------------------------------------------------------- giao diện tối
function lum(hex) {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || "").trim());
  if (!m) return null;
  const n = parseInt(m[1], 16);
  return (0.2126 * (n >> 16) + 0.7152 * ((n >> 8) & 255) + 0.0722 * (n & 255)) / 255;
}
export function applyTheme() {
  const q = new URLSearchParams(location.search);
  let dark = q.has("dark") ? true : q.has("light") ? false : null;
  if (dark === null) {
    try {
      const th = window.Office && Office.context && Office.context.officeTheme;
      const l = th && lum(th.bodyBackgroundColor);
      if (l !== null && l !== undefined) dark = l < 0.4;
    } catch (e) { /* Excel cũ không có officeTheme */ }
  }
  document.documentElement.dataset.theme = dark ? "dark" : "light";
}

// ---------------------------------------------------------------- dải file đang mở
export function refreshFileBar(extra) {
  const bar = $("filebar");
  if (!bar) return;
  let url = "";
  try { url = (window.Office && Office.context && Office.context.document && Office.context.document.url) || ""; } catch (e) { /* ngoài Excel */ }
  const name = url ? url.split(/[\\/]/).pop() : "";
  const inExcel = !!(window.Office && Office.context && Office.context.document);
  $("fb-name").textContent = name || (inExcel ? "File chưa lưu" : "Ngoài Excel – mở add-in trong Excel");
  $("fb-state").textContent = extra || (name ? "" : inExcel ? "Ctrl+S trước khi đọc" : "");
  bar.classList.toggle("warn", inExcel && !name);
  bar.classList.toggle("ok", !!extra);
}

// ---------------------------------------------------------------- thanh bước Tạo khung + nút dính đáy
function initStepper() {
  const list = $("k-stepper");
  if (!list) return;
  const items = [...list.querySelectorAll("li")];
  const cards = items.map((li) => $(li.dataset.s));
  const vis = (el) => el && !el.classList.contains("hidden");
  let cur = 0;
  const paint = () => {
    const done = vis($("k-result"));
    items.forEach((li, i) => {
      const reach = vis(cards[i]);
      const passed = done || (reach && cards.slice(i + 1).some(vis) && i < cur);
      li.classList.toggle("on", reach);
      li.classList.toggle("done", done || (i === 0 && vis(cards[1])) || passed);
      li.classList.toggle("cur", !done && reach && i === cur);
    });
  };
  items.forEach((li, i) => li.onclick = () => { if (vis(cards[i])) cards[i].scrollIntoView({ behavior: "smooth", block: "start" }); });
  // bước hiện tại = thẻ đã cuộn tới gần đầu khung nhìn
  window.addEventListener("scroll", () => {
    let best = 0;
    cards.forEach((c, i) => { if (vis(c) && c.getBoundingClientRect().top < 160) best = i; });
    if (best !== cur) { cur = best; paint(); }
  }, { passive: true });

  // nút Dựng khung: khi bước 4 đã hiện, chuyển vào thanh đáy cố định (vẫn là đúng nút cũ – sự kiện giữ nguyên)
  const btn = $("k-build"), home = $("k-buildrow");
  const bar = document.createElement("div");
  bar.className = "actbar hidden"; bar.id = "k-actbar";
  document.body.appendChild(bar);
  const place = () => {
    const show = vis($("tab-khung")) && vis($("k-step4"));
    if (show && btn.parentElement !== bar) bar.appendChild(btn);
    if (!show && btn.parentElement !== home) home.appendChild(btn);
    bar.classList.toggle("hidden", !show);
    home.classList.toggle("hidden", show);
    document.body.classList.toggle("has-act", show);
    paint();
  };
  const mo = new MutationObserver(place);
  ["k-step1", "k-step2", "k-step3", "k-step4", "k-result", "tab-khung"].forEach((id) => $(id) && mo.observe($(id), { attributes: true, attributeFilter: ["class"] }));
  place();
}

// ---------------------------------------------------------------- Nâng cao (Điền giá)
function initAdvanced() {
  const adv = $("n-adv");
  if (!adv) return;
  const fields = [...adv.querySelectorAll("input")].filter((x) => x.id !== "n-ncol");
  const used = () => fields.filter((x) => (x.type === "checkbox" ? x.checked : x.value.trim() !== "")).length;
  const sum = adv.querySelector("summary");
  let badge = sum.querySelector(".cnt");
  if (!badge) { badge = document.createElement("b"); badge.className = "cnt hidden"; sum.appendChild(badge); }
  const upd = () => {
    const n = used();
    badge.textContent = n ? `${n} đang dùng` : "";
    badge.classList.toggle("hidden", !n);
    if (n) adv.open = true;
  };
  fields.forEach((x) => { x.addEventListener("input", upd); x.addEventListener("change", upd); });
  setInterval(upd, 1500);   // app có thể tự đặt giá trị (VD đọc lại báo giá) – cập nhật nhẹ, không tốn
  upd();
}

export function initUi() {
  applyTheme();
  refreshFileBar();
  initStepper();
  initAdvanced();
  window.addEventListener("focus", () => refreshFileBar());
  try {
    if (window.Office && Office.context && Office.context.document && Office.EventType && Office.EventType.OfficeThemeChanged)
      Office.context.document.addHandlerAsync(Office.EventType.OfficeThemeChanged, applyTheme);
  } catch (e) { /* không hỗ trợ: theo theme lúc mở pane */ }
}
