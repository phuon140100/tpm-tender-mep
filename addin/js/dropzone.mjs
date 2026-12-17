// Lucian UX/UI Prompt #432 · MIT License (c) 2026 Seokwoooo · https://lucianlabs.dev/uxui-prompt/#432
// Ô thả báo giá (yêu cầu người dùng 17.12.2026): kéo file vào thì viền sáng lên, thả ra thì tờ giấy rơi xuống, vòng quanh
// chạy theo việc ĐỌC báo giá thật (onFile trả về Promise), xong hiện dấu tích xanh. Bấm/Enter/Space để chọn file.
// Màu theo biến của style.css (add-in chỉ có giao diện sáng). Chỉ hiển thị – không chứa quy tắc nghiệp vụ.
const CSS = `
.u432,.u432 *,.u432 *::before,.u432 *::after{box-sizing:border-box}
.u432{position:relative;width:100%;min-width:0;display:grid;grid-template-columns:minmax(0,1fr);place-items:center;margin:4px 0 12px;color:var(--k)}
.u432-dz{position:relative;width:100%;height:200px;border-radius:22px;display:grid;grid-template-columns:minmax(0,1fr);place-items:center;overflow:hidden;background:color-mix(in srgb,var(--k) 2.5%,transparent);cursor:pointer;transform:scale(var(--k432,1));transition:background-color .25s cubic-bezier(.2,.8,.2,1),transform .5s cubic-bezier(.3,1.5,.5,1)}
.u432-dz::before{content:"";position:absolute;inset:0;border-radius:inherit;border:1.5px dashed var(--line2);transition:border-color .25s cubic-bezier(.2,.8,.2,1)}
.u432-dz:hover::before{border-color:color-mix(in srgb,var(--k) 30%,transparent)}
.u432.is-drag .u432-dz{--k432:1.03;background:var(--y2)}
.u432.is-drag .u432-dz::before{border-style:solid;border-color:var(--yb)}
.u432 .u432-dz:focus-visible{outline:2px solid var(--yb);outline-offset:3px}
.u432-idle,.u432-up{grid-area:1/1;display:flex;flex-direction:column;align-items:center;text-align:center;padding:0 14px;width:100%;min-width:0}
.u432-idle{transition:opacity .25s cubic-bezier(.2,.8,.2,1),transform .45s cubic-bezier(.3,1.5,.5,1)}
.u432.is-up .u432-idle{opacity:0;transform:scale(.85);pointer-events:none}
.u432-ar{width:58px;height:58px;margin-bottom:14px;border-radius:18px;display:grid;place-items:center;background:var(--card);box-shadow:0 0 0 1px var(--line),0 10px 22px -12px rgba(0,0,0,.3);color:var(--mut);animation:u432-bob 2.6s ease-in-out infinite;transition:color .2s,transform .4s cubic-bezier(.3,1.6,.5,1)}
.u432-ar svg{width:24px;height:24px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
@keyframes u432-bob{50%{transform:translateY(-5px)}}
.u432.is-drag .u432-ar{color:var(--k);animation:none;transform:translateY(-8px) scale(1.08)}
.u432-idle b{font-size:14px;font-weight:650;letter-spacing:-.015em;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.u432-idle b+b{display:none;color:var(--k)}
.u432.is-drag .u432-idle b:first-of-type{display:none}
.u432.is-drag .u432-idle b+b{display:block}
.u432-idle small{margin-top:5px;max-width:100%;font-size:12px;color:var(--mut2)}
.u432-br{padding:0;border:0;background:none;font:inherit;font-weight:650;color:var(--k);cursor:pointer;text-decoration:underline;text-underline-offset:3px;text-decoration-color:var(--yb)}
.u432-up{opacity:0;pointer-events:none}
.u432.is-up .u432-up{opacity:1}
.u432.is-out .u432-up{opacity:0;transform:translateY(10px) scale(.94);transition:opacity .3s cubic-bezier(.2,.8,.2,1),transform .35s cubic-bezier(.2,.8,.2,1)}
.u432-st{position:relative;width:112px;height:112px;display:grid;place-items:center}
.u432-ring{position:absolute;inset:0;width:112px;height:112px;transform:rotate(-90deg)}
.u432-ring circle{fill:none;stroke-width:4;stroke-linecap:round}
.u432-ring .tk{stroke:var(--line)}
.u432-ring .pg{stroke:var(--yb);stroke-dasharray:289;stroke-dashoffset:289;transition:stroke .3s cubic-bezier(.2,.8,.2,1)}
.u432.is-done .u432-ring .pg{stroke:var(--g)}
.u432.is-err .u432-ring .pg{stroke:var(--r)}
.u432-doc{width:50px;height:62px;overflow:visible}
.u432.is-up .u432-doc{animation:u432-drop .75s cubic-bezier(.3,1.2,.5,1) both}
@keyframes u432-drop{0%{transform:translateY(-150px) rotate(-14deg);opacity:0}45%{transform:translateY(4px) rotate(2deg) scale(1.06,.9);opacity:1}65%{transform:translateY(-3px) scale(.98,1.03)}100%{transform:none}}
.u432-doc .pp{fill:var(--card);stroke:var(--line2);stroke-width:1.4}
.u432-doc .fd{fill:var(--line)}
.u432-doc .ln{fill:var(--line2)}
.u432-doc .tg{fill:var(--c432,#E5484D)}
.u432-doc text{font:800 8.5px/1 system-ui,sans-serif;fill:#fff;letter-spacing:.02em}
.u432-ok{position:absolute;right:18px;bottom:16px;width:28px;height:28px;border-radius:50%;display:grid;place-items:center;background:var(--g);color:var(--card);box-shadow:0 0 0 3px var(--card),0 6px 14px -6px var(--g);opacity:0;transform:scale(.2)}
.u432-ok svg{width:15px;height:15px;fill:none;stroke:currentColor;stroke-width:3;stroke-linecap:round;stroke-linejoin:round}
.u432.is-done .u432-ok{opacity:1;transform:none;transition:opacity .15s,transform .55s cubic-bezier(.3,1.9,.5,1)}
.u432-nm{margin:12px 0 0;font-size:13px;font-weight:600;font-variant-numeric:tabular-nums;max-width:100%;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.u432-nm small{font-weight:500;color:var(--mut2)}
.u432.is-err .u432-nm small{color:var(--r)}
.u432-file{position:absolute;width:1px;height:1px;opacity:0;pointer-events:none}
.u432-live{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap;margin:0}
@media (prefers-reduced-motion:reduce){.u432,.u432 *,.u432 *::before,.u432 *::after{animation-duration:.001ms!important;animation-iteration-count:1!important;transition-duration:.001ms!important}}
`;
const COL = { pdf: "#E5484D", xlsx: "#1D7A46", xlsm: "#1D7A46", xls: "#1D7A46" };

// opts: { accept: [".xlsx",".pdf"…], label, hint, input (input[type=file] có sẵn – giữ id/handler cũ), onFile(file) -> Promise }
export function createDropzone(host, opts) {
  if (!document.getElementById("u432-css")) {
    const st = document.createElement("style"); st.id = "u432-css"; st.textContent = CSS; document.head.appendChild(st);
  }
  const root = document.createElement("div");
  root.className = "u432";
  root.innerHTML = `<div class="u432-dz" tabindex="0" role="button" aria-label="${opts.label}">
      <div class="u432-idle">
        <span class="u432-ar" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="M12 16V5M7 9.5 12 4.5l5 5"/><path d="M5 15v2.5A2.5 2.5 0 0 0 7.5 20h9a2.5 2.5 0 0 0 2.5-2.5V15"/></svg></span>
        <b class="u432-t1"></b><b aria-hidden="true">Thả ra để đọc báo giá</b>
        <small>hoặc <button type="button" class="u432-br" tabindex="-1">chọn file</button> · <span class="u432-hint"></span></small>
      </div>
      <div class="u432-up" aria-hidden="true">
        <div class="u432-st">
          <svg class="u432-ring" viewBox="0 0 100 100"><circle class="tk" cx="50" cy="50" r="46"/><circle class="pg" cx="50" cy="50" r="46"/></svg>
          <svg class="u432-doc" viewBox="0 0 50 62"><path class="pp" d="M6 1h26l15 15v39a6 6 0 0 1-6 6H6a6 6 0 0 1-6-6V7a6 6 0 0 1 6-6z"/><path class="fd" d="M32 1v10a5 5 0 0 0 5 5h10z"/><rect class="ln" x="9" y="22" width="24" height="3" rx="1.5"/><rect class="ln" x="9" y="29" width="30" height="3" rx="1.5"/><rect class="tg" x="-4" y="40" width="28" height="14" rx="3.5"/><text x="10" y="50" text-anchor="middle">PDF</text></svg>
          <span class="u432-ok"><svg viewBox="0 0 24 24"><path d="m5 12.5 4.5 4.5L19 7.5"/></svg></span>
        </div>
        <p class="u432-nm"></p>
      </div>
    </div>
    <p class="u432-live" role="status"></p>`;
  const q = (s) => root.querySelector(s);
  const dz = q(".u432-dz"), ring = q(".u432-ring .pg"), nm = q(".u432-nm"), tag = q(".u432-doc .tg"), tagT = q(".u432-doc text");
  const live = q(".u432-live"), t1 = q(".u432-t1");
  q(".u432-hint").textContent = opts.hint || "";
  const idleText = "Thả file báo giá vào đây";
  t1.textContent = idleText;
  // giữ input file cũ (id, accept, handler) – chuyển vào trong ô thả
  const file = opts.input;
  file.classList.add("u432-file"); file.hidden = false; file.tabIndex = -1; file.setAttribute("aria-hidden", "true");
  dz.appendChild(file);
  const rm = () => window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  let busy = false, raf = 0;
  // pane bị ẩn thì trình duyệt dừng requestAnimationFrame -> dùng setTimeout để việc vẫn kết thúc
  const tick = (fn) => document.hidden ? setTimeout(() => fn(performance.now()), 60) : requestAnimationFrame(fn);
  const later = (fn, ms) => setTimeout(() => { if (root.isConnected) fn(); }, ms);
  const size = (b) => b < 1048576 ? Math.max(1, Math.round(b / 1024)) + "KB" : (b / 1048576).toFixed(1) + "MB";
  const small = (t) => { nm.querySelector("small").textContent = "· " + t; };
  const okType = (f) => !opts.accept || opts.accept.some((x) => f.name.toLowerCase().endsWith(x));

  async function upload(f) {
    if (busy || !f) return;
    busy = true;
    const ext = (/\.([a-z0-9]+)$/i.exec(f.name) || [, "file"])[1].toLowerCase();
    tag.style.setProperty("--c432", COL[ext] || "#6B7280");
    tagT.textContent = ext.slice(0, 4).toUpperCase();
    root.classList.remove("is-done", "is-out", "is-err", "is-drag");
    root.classList.add("is-up");
    ring.style.strokeDashoffset = 289;
    nm.textContent = f.name + " ";
    nm.appendChild(document.createElement("small")).textContent = "· 0%";
    // vòng chạy theo việc đọc thật: tiến dần tới ~90% trong lúc chờ, xong thì đầy
    const t0 = performance.now() + (rm() ? 0 : 450), dur = rm() ? 300 : 1500;
    let state = okType(f) ? "run" : "bad", err = "Chỉ nhận " + (opts.accept || []).join(", ");
    if (state === "run") Promise.resolve().then(() => opts.onFile(f)).then(() => { state = "ok"; }, (e) => { state = "bad"; err = (e && e.message) || String(e); });
    let shown = 0;
    cancelAnimationFrame(raf); clearTimeout(raf);
    const step = (now) => {
      if (!root.isConnected) return;
      const k = Math.max(0, Math.min(1, (now - t0) / dur)), e = k < .5 ? 2 * k * k : 1 - Math.pow(-2 * k + 2, 2) / 2;
      const cap = state === "run" ? .9 : state === "bad" ? .18 : 1;
      shown = state === "ok" ? Math.max(shown, Math.min(1, e)) : Math.min(e, cap);
      if (state === "run" && k >= 1) shown = Math.min(.97, shown + (0.97 - shown) * 0.01);
      ring.style.strokeDashoffset = (289 * (1 - shown)).toFixed(1);
      small(state === "run" && k >= 1 ? "đang đọc báo giá…" : Math.round(shown * 100) + "%");
      if (state === "run" || k < 1) { raf = tick(step); return; }
      if (state === "bad") { root.classList.add("is-err"); small(err); live.textContent = err; }
      else {
        ring.style.strokeDashoffset = 0;
        root.classList.add("is-done"); small(size(f.size)); live.textContent = f.name + " – đã đọc";
        t1.textContent = f.name; t1.title = f.name;
      }
      later(() => {
        root.classList.add("is-out");
        later(() => { root.classList.remove("is-up", "is-done", "is-out", "is-err"); busy = false; }, 350);
      }, state === "bad" ? 2600 : (rm() ? 900 : 1700));
    };
    raf = tick(step);
  }
  dz.addEventListener("click", (e) => { if (!busy && e.target !== file) file.click(); });
  dz.addEventListener("keydown", (e) => { if ((e.key === "Enter" || e.key === " ") && !busy) { e.preventDefault(); file.click(); } });
  file.addEventListener("click", (e) => e.stopPropagation());
  file.addEventListener("change", () => { const f = file.files[0]; file.value = ""; upload(f); });
  let depth = 0;
  dz.addEventListener("dragenter", (e) => { e.preventDefault(); depth++; if (!busy) root.classList.add("is-drag"); });
  dz.addEventListener("dragover", (e) => { e.preventDefault(); if (e.dataTransfer) e.dataTransfer.dropEffect = "copy"; });
  dz.addEventListener("dragleave", () => { depth = Math.max(0, depth - 1); if (!depth) root.classList.remove("is-drag"); });
  dz.addEventListener("drop", (e) => { e.preventDefault(); depth = 0; root.classList.remove("is-drag"); if (e.dataTransfer && e.dataTransfer.files.length) upload(e.dataTransfer.files[0]); });
  host.appendChild(root);
  return { el: root, upload, reset() { t1.textContent = idleText; t1.title = ""; } };
}
