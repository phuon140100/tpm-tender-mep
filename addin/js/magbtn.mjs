// Lucian UX/UI Prompt #002 · MIT License (c) 2026 Seokwoooo · https://lucianlabs.dev/uxui-prompt/#002
// Nút mũi tên "từ hút" (yêu cầu người dùng 17.12.2026): nút đầu tab Tạo khung / Gửi giá – chỉ làm việc trên FILE ĐANG MỞ.
// Nút và chữ bị hút theo chuột ở độ sâu khác nhau; rê chuột thì vòng tròn bên phải tràn cả nút; bấm thì mũi tên bay ra
// rồi quay lại từ phía bên kia, chữ đổi sang nhãn "đang làm". Màu theo biến của style.css (add-in chỉ có giao diện sáng).
// HTML nằm sẵn trong taskpane.html (giữ id nút cho app.mjs); module này chỉ nạp CSS + gắn chuyển động. Không có quy tắc nghiệp vụ.
const CSS = `
.u002,.u002 *,.u002 *::before,.u002 *::after{box-sizing:border-box}
.u002{--bg:var(--k);--fg:var(--card);--blob:linear-gradient(135deg,#8B6CFF,#4F8DFF 60%,#2FC7B4);
  --e002:cubic-bezier(.2,.8,.2,1);--s002:cubic-bezier(.34,1.45,.64,1);
  position:relative;width:100%;max-width:340px;height:200px;margin:0 auto;display:grid;place-items:center;
  color:var(--k);-webkit-tap-highlight-color:transparent;isolation:isolate}
.u002 button{font:inherit;cursor:pointer}
.u002-mag{transition:translate .9s var(--s002);max-width:100%}
.u002-btn{position:relative;display:flex;align-items:center;gap:18px;height:76px;max-width:100%;padding:0 10px 0 32px;border:0;border-radius:999px;background:var(--bg);color:var(--fg);overflow:hidden;isolation:isolate;
  box-shadow:0 24px 40px -24px rgba(40,24,110,.6),0 0 0 1px color-mix(in srgb,var(--fg) 8%,transparent);
  transition:transform .6s var(--s002),box-shadow .6s var(--e002)}
.u002-btn:hover{box-shadow:0 30px 52px -22px rgba(91,72,255,.7),0 0 0 1px transparent}
.u002-btn:active{transform:scale(.96)}
.u002-btn:disabled{opacity:.5;cursor:default}
.u002 .u002-btn:focus-visible{outline:2px solid var(--yb);outline-offset:5px}
.u002-fill{position:absolute;inset:0;z-index:-1;background:var(--blob);clip-path:circle(28px at calc(100% - 38px) 50%);transition:clip-path .8s var(--e002)}
.u002-btn:hover .u002-fill,.u002-btn:focus-visible .u002-fill{clip-path:circle(160% at calc(100% - 38px) 50%)}
.u002-txt{position:relative;overflow:hidden;padding:5px 0;font-size:19px;font-weight:700;letter-spacing:-.03em;white-space:nowrap;transition:translate .7s var(--s002),color .5s var(--e002)}
.u002-btn:hover .u002-txt{color:#fff}
.u002-txt span{display:block;transition:transform .6s var(--s002),opacity .35s var(--e002)}
.u002-txt span+span{position:absolute;left:0;top:5px;transform:translateY(130%);opacity:0}
.u002[data-state="go"] .u002-txt span:first-child{transform:translateY(-130%);opacity:0}
.u002[data-state="go"] .u002-txt span+span{transform:none;opacity:1}
.u002-orb{position:relative;width:56px;height:56px;border-radius:50%;display:grid;place-items:center;color:#fff;overflow:hidden;flex:none;transition:translate .7s var(--s002)}
.u002-orb svg{position:absolute;width:22px;height:22px;fill:none;stroke:currentColor;stroke-width:2.4;stroke-linecap:round;stroke-linejoin:round}
.u002-orb svg:last-child{transform:translateX(-46px)}
.u002[data-state="go"] .u002-orb svg:first-child{animation:u002-out .55s var(--e002) forwards}
.u002[data-state="go"] .u002-orb svg:last-child{animation:u002-in .6s var(--s002) .28s forwards}
@keyframes u002-out{to{transform:translateX(46px)}}
@keyframes u002-in{to{transform:none}}
.u002-glow{position:absolute;left:50%;top:50%;width:300px;max-width:100%;height:110px;margin:-40px 0 0 -150px;border-radius:50%;background:var(--blob);filter:blur(36px);opacity:0;z-index:-1;transition:opacity .7s var(--e002);pointer-events:none}
.u002:hover .u002-glow{opacity:.45}
.u002-live{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}
@media (prefers-reduced-motion:reduce){.u002,.u002 *,.u002 *::before,.u002 *::after{animation-duration:.001ms!important;animation-iteration-count:1!important;transition-duration:.001ms!important}}
`;

let injected = false;
function inject() {
  if (injected) return;
  injected = true;
  const st = document.createElement("style");
  st.textContent = CSS;
  document.head.appendChild(st);
}

/** Gắn chuyển động cho mọi .u002 trong `scope` (HTML có sẵn). Bấm nút: hoạt ảnh + đọc nhãn thứ hai cho trình đọc màn hình;
 *  việc thật do app.mjs gắn vào onclick của nút (id giữ nguyên). */
export function initMagButtons(scope = document) {
  inject();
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
