// Lucian UX/UI Prompt #453 · MIT License (c) 2026 Seokwoooo · https://lucianlabs.dev/uxui-prompt/#453
// Dòng "đang làm" của thanh trạng thái (yêu cầu người dùng 17.12.2026): chữ bước hiện tại có vệt sáng chạy qua, ngôi sao
// xoay–thở; bấm để mở danh sách các bước (hiện lần lượt); xong thì tự gập lại thành "<kết quả> · 4s", bấm lại xem các bước.
// Màu theo biến của style.css (add-in chỉ có giao diện sáng). Chỉ hiển thị – không chứa quy tắc nghiệp vụ.
const CSS = `
.u453{position:relative;color:var(--k)}
.u453,.u453 *{box-sizing:border-box}
.u453-h{display:flex;align-items:center;gap:8px;width:100%;min-height:24px;margin:-3px 0 -3px -6px;padding:0 6px;border:0;border-radius:11px;background:none;font:inherit;font-size:12.5px;font-weight:500;letter-spacing:-.01em;color:var(--mut);text-align:left;cursor:pointer;transition:background-color .2s cubic-bezier(.2,.8,.2,1),color .2s cubic-bezier(.2,.8,.2,1)}
.u453-h:hover{background:color-mix(in srgb,var(--k) 6%,transparent);color:var(--k)}
.u453 .u453-h:focus-visible{outline:2px solid var(--yb);outline-offset:1px}
.u453-ic{flex:none;width:16px;height:16px;color:var(--yb);transition:color .5s cubic-bezier(.2,.8,.2,1)}
.u453-ic svg{display:block;width:16px;height:16px;fill:currentColor}
.u453.is-done .u453-ic{color:var(--mut2)}
.u453.is-done.is-ok .u453-ic{color:var(--g)}
.u453.is-done.is-bad .u453-ic{color:var(--r)}
.u453-tx{display:grid;flex:1;min-width:0}
.u453-tx>span{grid-area:1/1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;transition:opacity .4s cubic-bezier(.2,.8,.2,1),transform .5s cubic-bezier(.2,.8,.2,1),filter .4s cubic-bezier(.2,.8,.2,1)}
.u453-a{color:var(--mut2);background:linear-gradient(100deg,var(--mut2) 0 36%,var(--k) 50%,var(--mut2) 64% 100%);background-size:280% 100%;background-position:100% 0;-webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent;animation:u453-sh 1.9s cubic-bezier(.45,0,.55,1) infinite}
@keyframes u453-sh{to{background-position:0 0}}
.u453-b{opacity:0;transform:translateY(7px);filter:blur(3px);color:var(--k)}
.u453.is-done .u453-a{opacity:0;transform:translateY(-7px);filter:blur(3px)}
.u453.is-done .u453-b{opacity:1;transform:none;filter:none}
.u453-cv{flex:none;width:15px;height:15px;margin-left:-2px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;opacity:.75;transition:transform .45s cubic-bezier(.3,1.5,.5,1)}
.u453-h[aria-expanded="true"] .u453-cv{transform:rotate(90deg)}
.u453-pn{display:grid;grid-template-rows:0fr;transition:grid-template-rows .5s cubic-bezier(.3,.9,.3,1)}
.u453-h[aria-expanded="true"]+.u453-pn{grid-template-rows:1fr}
.u453-in{min-height:0;overflow:hidden}
.u453-ls{max-height:40vh;overflow-y:auto;margin:6px 0 2px 8px;padding:1px 0 1px 17px;border-left:1.5px solid var(--line2);opacity:0;transform:translateY(-4px);transition:opacity .3s cubic-bezier(.2,.8,.2,1),transform .45s cubic-bezier(.2,.8,.2,1)}
.u453-h[aria-expanded="true"]+.u453-pn .u453-ls{opacity:1;transform:none;transition-delay:.06s}
.u453-ln{display:grid;grid-template-rows:0fr;margin:0;opacity:0;transform:translateY(5px);filter:blur(3px);transition:grid-template-rows .45s cubic-bezier(.2,.8,.2,1),opacity .45s cubic-bezier(.2,.8,.2,1) .08s,transform .55s cubic-bezier(.3,1.4,.5,1) .08s,filter .45s cubic-bezier(.2,.8,.2,1) .08s}
.u453-ln.is-on{grid-template-rows:1fr;opacity:1;transform:none;filter:none}
.u453-ln>span{min-height:0;overflow:hidden}
.u453-ln>span>span{display:block;padding:3px 0;font-size:12px;line-height:18px;color:var(--mut);transition:color .5s cubic-bezier(.2,.8,.2,1)}
.u453.is-done .u453-ln>span>span{color:var(--mut2)}
.u453-live{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}
@media (prefers-reduced-motion:reduce){.u453,.u453 *{animation-duration:.001ms!important;animation-iteration-count:1!important;transition-duration:.001ms!important}}
`;
const STAR = '<svg viewBox="0 0 24 24"><path d="M12 1.6c.8 5.3 5.1 9.6 10.4 10.4-5.3.8-9.6 5.1-10.4 10.4C11.2 17.1 6.9 12.8 1.6 12 6.9 11.2 11.2 6.9 12 1.6Z"/></svg>';
const SPIN = 2400;
let uidN = 0;

export function createThinking(host) {
  if (!document.getElementById("u453-css")) {
    const st = document.createElement("style"); st.id = "u453-css"; st.textContent = CSS; document.head.appendChild(st);
  }
  const uid = "u453p" + (++uidN);
  const root = document.createElement("div");
  root.className = "u453";
  root.innerHTML = `<button type="button" class="u453-h" aria-expanded="false" aria-controls="${uid}">
      <span class="u453-ic" aria-hidden="true">${STAR}</span>
      <span class="u453-tx"><span class="u453-a"></span><span class="u453-b" aria-hidden="true"></span></span>
      <svg class="u453-cv" viewBox="0 0 24 24" aria-hidden="true"><path d="m9.5 6 6 6-6 6"/></svg>
    </button>
    <div class="u453-pn" id="${uid}"><div class="u453-in"><div class="u453-ls"></div></div></div>
    <p class="u453-live" role="status"></p>`;
  const q = (s) => root.querySelector(s);
  const h = q(".u453-h"), a = q(".u453-a"), b = q(".u453-b"), ls = q(".u453-ls"), live = q(".u453-live"), ic = q(".u453-ic svg");
  const rm = () => window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  const setOpen = (v) => h.setAttribute("aria-expanded", v ? "true" : "false");
  h.addEventListener("click", (e) => { e.stopPropagation(); setOpen(h.getAttribute("aria-expanded") !== "true"); });
  h.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && h.getAttribute("aria-expanded") === "true") { e.preventDefault(); e.stopPropagation(); setOpen(false); }
  });
  let spin = null, t0 = 0, running = false, last = "";
  function line(msg) {
    const p = document.createElement("p");
    p.className = "u453-ln";
    p.innerHTML = "<span><span></span></span>";
    p.firstChild.firstChild.textContent = msg;
    ls.appendChild(p);
    requestAnimationFrame(() => requestAnimationFrame(() => { p.classList.add("is-on"); ls.scrollTop = ls.scrollHeight; }));
  }
  const api = {
    el: root,
    get running() { return running; },
    // một bước mới của việc đang chạy (lần đầu: bắt đầu đếm giờ, xóa các bước cũ)
    step(msg) {
      if (!running) {
        running = true; t0 = performance.now(); last = ""; ls.textContent = "";
        root.classList.remove("is-done", "is-ok", "is-bad");
        a.removeAttribute("aria-hidden"); b.setAttribute("aria-hidden", "true");
        if (spin) spin.cancel();
        spin = !rm() && ic.animate ? ic.animate([{ transform: "rotate(0deg) scale(1)" }, { transform: "rotate(180deg) scale(.78)" },
          { transform: "rotate(360deg) scale(1)" }], { duration: SPIN, iterations: Infinity }) : null;
      }
      if (msg === last) return;
      last = msg;
      a.textContent = msg;
      line(msg);
    },
    // kết thúc: gập lại, "<kết quả> · Ns"; kind = ok | bad | ""
    finish(msg, kind = "") {
      const s = Math.max(1, Math.round((performance.now() - t0) / 1000));
      running = false;
      if (msg) line(msg);
      b.textContent = (msg || "Xong") + " · " + s + "s";
      b.title = msg || "";
      root.classList.add("is-done");
      if (kind === "ok") root.classList.add("is-ok");
      if (kind === "bad") root.classList.add("is-bad");
      a.setAttribute("aria-hidden", "true"); b.removeAttribute("aria-hidden");
      setOpen(false);
      live.textContent = (msg || "Xong") + " – " + s + " giây";
      if (spin) {
        const p = ((spin.currentTime || 0) % SPIN) / SPIN, deg = p * 360, sc = p < .5 ? 1 - .44 * p : .78 + .44 * (p - .5);
        spin.cancel(); spin = null;
        ic.animate([{ transform: `rotate(${deg}deg) scale(${sc})` }, { transform: `rotate(${Math.ceil((deg + 25) / 90) * 90}deg) scale(1)` }],
          { duration: 750, easing: "cubic-bezier(.3,1.45,.5,1)", fill: "forwards" });
      }
    },
  };
  host.appendChild(root);
  return api;
}
