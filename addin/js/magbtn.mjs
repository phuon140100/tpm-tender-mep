// Lucian UX/UI Prompt #002 · MIT License (c) 2026 Seokwoooo · https://lucianlabs.dev/uxui-prompt/#002
// Nút mũi tên "từ hút" (yêu cầu người dùng 17.12.2026): nút đầu tab Tạo khung / Gửi giá – chỉ làm việc trên FILE ĐANG MỞ.
// Nút và chữ bị hút theo chuột ở độ sâu khác nhau; rê chuột thì vòng tròn bên phải tràn cả nút; bấm thì mũi tên bay ra
// rồi quay lại từ phía bên kia, chữ đổi sang nhãn "đang làm". Màu theo biến của style.css (add-in chỉ có giao diện sáng).
// HTML nằm sẵn trong taskpane.html (giữ id nút cho app.mjs); module này chỉ gắn chuyển động. Không có quy tắc nghiệp vụ.
// CSS của nút nằm trong css/style.css (mục #002) – không nạp bằng JS nữa (17.12.2026).

/** Gắn chuyển động cho mọi .u002 trong `scope` (HTML có sẵn). Bấm nút: hoạt ảnh + đọc nhãn thứ hai cho trình đọc màn hình;
 *  việc thật do app.mjs gắn vào onclick của nút (id giữ nguyên). */
export function initMagButtons(scope = document) {
  const rm = () => window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  scope.querySelectorAll(".u002").forEach((root) => {
    if (root.dataset.ready) return;
    root.dataset.ready = "1";
    root.dataset.state = "idle";
    const btn = root.querySelector(".u002-btn"), mag = root.querySelector(".u002-mag");
    const txt = root.querySelector(".u002-txt"), orb = root.querySelector(".u002-orb"), live = root.querySelector(".u002-live");
    const go = (txt.querySelector("span+span") || {}).textContent || "";
    let t = 0;
    root.addEventListener("pointermove", (e) => {
      if (rm()) return;
      const r = btn.getBoundingClientRect();
      const dx = e.clientX - (r.left + r.width / 2), dy = e.clientY - (r.top + r.height / 2);
      const p = Math.max(0, 1 - Math.hypot(dx, dy) / 240);
      mag.style.translate = (dx * 0.12 * p).toFixed(1) + "px " + (dy * 0.22 * p).toFixed(1) + "px";
      txt.style.translate = (dx * 0.05 * p).toFixed(1) + "px " + (dy * 0.08 * p).toFixed(1) + "px";
      orb.style.translate = (dx * 0.1 * p).toFixed(1) + "px " + (dy * 0.14 * p).toFixed(1) + "px";
    });
    root.addEventListener("pointerleave", () => { mag.style.translate = txt.style.translate = orb.style.translate = "0px 0px"; });
    btn.addEventListener("click", () => {
      clearTimeout(t);
      root.dataset.state = "idle";
      void btn.offsetWidth;
      root.dataset.state = "go";
      live.textContent = go;
      t = setTimeout(() => { if (root.isConnected) { root.dataset.state = "idle"; live.textContent = ""; } }, rm() ? 900 : 1900);
    });
  });
}
