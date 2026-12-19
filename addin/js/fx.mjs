// Hiệu ứng chuyển động (người dùng yêu cầu 19.12.2026 – "chuyên nghiệp hơn"). CHỈ là trình bày, không quy tắc nghiệp vụ.
// Ý tưởng theo Lucian UX/UI Prompt (#039 tab viên thuốc trượt, #006 nút gợn sóng, #426 số đếm lên – MIT (c) 2026 Seokwoooo,
// https://lucianlabs.dev/uxui-prompt/) và nguyên tắc chuyển động của animate-ui (lò xo, thoát nhanh hơn vào, tôn trọng
// "giảm chuyển động"). Mã tự viết bằng JS thuần – không chép mã React của animate-ui (giấy phép MIT + Commons Clause).
// Nạp lỗi thì add-in vẫn chạy bình thường (app.mjs bắt lỗi khi import).
const reduce = () => window.matchMedia && matchMedia("(prefers-reduced-motion: reduce)").matches;

// ---------------------------------------------------------------- #039 viên thuốc trượt dưới tab đang chọn
function initTabPill() {
  const nav = document.querySelector("header nav");
  if (!nav) return;
  const pill = document.createElement("span");
  pill.className = "tab-pill";
  pill.setAttribute("aria-hidden", "true");
  nav.prepend(pill);
  const place = () => {
    const a = nav.querySelector(".tab.active");
    if (!a || !a.offsetWidth) return;
    pill.style.width = a.offsetWidth + "px";
    pill.style.transform = `translateX(${a.offsetLeft - nav.clientLeft}px)`;
  };
  place();
  nav.classList.add("has-pill");
  setTimeout(() => pill.classList.add("ready"), 50);   // lần đặt đầu không trượt
  nav.addEventListener("click", () => setTimeout(place, 0));
  if (window.ResizeObserver) new ResizeObserver(place).observe(nav);
  new MutationObserver(place).observe(nav, { subtree: true, attributes: true, attributeFilter: ["class"] });
}

// ---------------------------------------------------------------- #006 gợn sóng khi bấm nút
function initRipple() {
  document.addEventListener("pointerdown", (e) => {
    const b = e.target.closest && e.target.closest(".btn, .tab, .ibtn");
    if (!b || b.disabled || reduce()) return;
    const r = b.getBoundingClientRect();
    const d = Math.max(r.width, r.height) * 2.2;
    const s = document.createElement("span");
    s.className = "ripple";
    s.style.cssText = `width:${d}px;height:${d}px;left:${e.clientX - r.left - d / 2}px;top:${e.clientY - r.top - d / 2}px`;
    b.appendChild(s);
    s.addEventListener("animationend", () => s.remove());
    setTimeout(() => s.remove(), 900);
  }, { passive: true });
}

// ---------------------------------------------------------------- #426 số ở ô KPI đếm lên khi kết quả hiện
// Chỉ chạy với ô chỉ chứa số (có dấu . , phân nghìn); hết hiệu ứng luôn trả đúng NGUYÊN chữ gốc.
const NUM = /^\s*(\d{1,3}(?:[.,\s]\d{3})+|\d+)\s*$/;
function countUp(el) {
  const txt = el.textContent;
  const m = NUM.exec(txt);
  if (!m || el.dataset.fxDone === txt) return;
  el.dataset.fxDone = txt;
  const sep = (/[.,\s]/.exec(m[1].replace(/^\d+/, "")) || [""])[0];
  const end = parseInt(m[1].replace(/\D/g, ""), 10);
  if (!(end > 1) || reduce()) return;
  const fmt = (n) => sep ? String(n).replace(/\B(?=(\d{3})+(?!\d))/g, sep) : String(n);
  const t0 = performance.now(), dur = Math.min(900, 350 + end * 4);
  // hẹn giờ thường (không dùng requestAnimationFrame: khung nhìn ẩn/bị hãm thì rAF dừng -> số kẹt ở 0)
  const tick = () => {
    const t = performance.now();
    if (!el.isConnected || el.textContent !== fmt(cur)) return;   // app đã vẽ lại / thay chữ -> dừng
    const k = Math.min(1, (t - t0) / dur);
    cur = Math.round(end * (1 - Math.pow(1 - k, 3)));
    el.textContent = k < 1 ? fmt(cur) : txt;
    if (k < 1) setTimeout(tick, 16);
  };
  let cur = 0;
  el.textContent = fmt(0);
  setTimeout(tick, 16);
  setTimeout(() => { if (el.isConnected && NUM.test(el.textContent) && el.dataset.fxDone === txt) el.textContent = txt; }, dur + 400);   // chốt chặn: luôn trả chữ gốc
}
function initCounters() {
  const scan = (root) => root.querySelectorAll && root.querySelectorAll(".kpi b").forEach(countUp);
  new MutationObserver((ms) => ms.forEach((m) => m.addedNodes.forEach((n) => n.nodeType === 1 && scan(n.parentElement || n))))
    .observe(document.body, { childList: true, subtree: true });
}

// ---------------------------------------------------------------- #251 thẻ / tab / thông báo hiện ra: gắn fx-in khi đổi từ ẩn -> hiện
function initReveal() {
  const hid = (c) => /(^|\s)hidden(\s|$)/.test(c || "");
  const play = (el, d = 0) => {
    el.classList.remove("fx-in");
    el.style.setProperty("--fx-d", d + "s");
    void el.offsetWidth;   // chạy lại hiệu ứng
    el.classList.add("fx-in");
  };
  let live = false;
  setTimeout(() => { live = true; }, 1500);   // lúc mở pane: không chạy (đang nạp Python)
  new MutationObserver((ms) => {
    if (!live || reduce()) return;
    const shown = ms.filter((m) => hid(m.oldValue) && !m.target.classList.contains("hidden")).map((m) => m.target);
    shown.forEach((el) => {
      if (el.classList.contains("pane")) {
        play(el);
        [...el.querySelectorAll(":scope > .card:not(.hidden)")].forEach((c, i) => play(c, Math.min(i, 4) * 0.05));
      } else if (el.classList.contains("card") || el.id === "status") play(el);
    });
  }).observe(document.body, { subtree: true, attributes: true, attributeFilter: ["class"], attributeOldValue: true });
}

export function initFx() {
  document.documentElement.classList.add("fx");
  for (const f of [initTabPill, initRipple, initCounters, initReveal]) {
    try { f(); } catch (e) { console.warn("Hiệu ứng lỗi (bỏ qua):", e); }
  }
}
