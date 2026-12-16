// Tách CHỮ của báo giá PDF thành từng dòng (theo tọa độ) để dien_ncc.read_pdf_lines xử lý.
// File này chỉ ĐỌC FILE, không có quy tắc nghiệp vụ (tách SL / đơn giá / thành tiền nằm trong dien_ncc.py).
export const PDFJS_VERSION = "4.10.38";
export const PDFJS_CDN = `https://cdn.jsdelivr.net/npm/pdfjs-dist@${PDFJS_VERSION}/build/`;

let _lib = null;
async function lib() {
  if (!_lib) {
    _lib = await import(PDFJS_CDN + "pdf.min.mjs");
    _lib.GlobalWorkerOptions.workerSrc = PDFJS_CDN + "pdf.worker.min.mjs";
  }
  return _lib;
}

// Gom các mẩu chữ cùng hàng (lệch y nhỏ), xếp trái -> phải. Trả [[dòng trang 1…], [dòng trang 2…]]; trang scan -> [].
export function linesOf(items) {
  const rows = [];
  for (const it of items) {
    if (!it.str || !it.str.trim()) continue;
    const x = it.transform[4], y = it.transform[5], h = Math.abs(it.transform[3]) || it.height || 8;
    let row = rows.find((r) => Math.abs(r.y - y) <= Math.max(2, h * 0.4));
    if (!row) rows.push((row = { y, items: [] }));
    row.items.push({ x, w: it.width || 0, s: it.str });
  }
  rows.sort((a, b) => b.y - a.y);
  return rows.map((r) => {
    r.items.sort((a, b) => a.x - b.x);
    let out = "", end = null;
    for (const t of r.items) {
      if (end !== null && t.x - end > 1) out += " ";
      out += t.s;
      end = t.x + t.w;
    }
    return out.replace(/\s+/g, " ").trim();
  });
}

// OCR (PDF scan, chốt 16.12.2026): từ Tesseract {text, bbox:{x0,y0,x1,y1}} -> dòng chữ cho dien_ncc.read_pdf_lines.
// Bảng báo giá scan: mô tả thường 2–3 dòng, còn SL / đơn giá / thành tiền nằm giữa ô -> lấy các cụm SỐ cùng hàng làm MỐC,
// gán chữ mô tả về mốc gần nhất theo chiều dọc (cùng khung hàng). Chữ không gần mốc nào giữ thành dòng riêng.
// Lượt OCR thứ 2 chỉ đọc chữ số (whitelist 0-9 . ,) đọc số trong bảng chính xác hơn lượt chữ: số của lượt 2 thay cho
// mẩu chữ lượt 1 chồng lên nó nếu mẩu đó ngắn (<= 3 ký tự) hoặc phần lớn là số; số định dạng nghìn (1.706.840) tin cậy cao
// thì thay luôn; số không chồng mẩu nào thì thêm vào.
export function mergeOcr(words, numWords) {
  if (!numWords || !numWords.length) return words;
  const ov = (a, b) => Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 0.3 * Math.min(a.x1 - a.x0, b.x1 - b.x0) &&
    Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > 0.4 * Math.min(a.y1 - a.y0, b.y1 - b.y0);
  const out = words.slice(), drop = new Set();
  for (const n of numWords) {
    const t = (n.text || "").trim();
    if (!/\d/.test(t) || (n.confidence ?? n.conf ?? 100) < 80) continue;
    const fmt = /^\d{1,3}([.,]\d{3})+([.,]\d{1,2})?$/.test(t);
    const hits = words.filter((w) => w.bbox && ov(w.bbox, n.bbox));
    if (!hits.length) { if (fmt || /^\d+$/.test(t)) out.push({ text: t, bbox: n.bbox }); continue; }
    const nd = t.replace(/\D/g, "").length;
    if (hits.some((w) => { const s = (w.text || "").replace(/[^\d.,]/g, ""); return s.replace(/\D/g, "").length > nd; })) continue;   // lượt 1 đọc được số dài hơn
    const weak = hits.every((w) => { const s = (w.text || "").trim(); return s.length <= 3 || (s.replace(/\D/g, "").length >= s.length * 0.5); });
    if (weak || (fmt && (n.confidence ?? n.conf ?? 100) >= 85 && hits.every((w) => !/[a-zà-ỹ]{4,}/i.test(w.text) || /\d/.test(w.text)))) {
      hits.forEach((w) => drop.add(w));
      out.push({ text: t, bbox: n.bbox });
    }
  }
  return out.filter((w) => !drop.has(w));
}

const NUMW = /^[\d.,]{2,}$/;
export function linesFromOcr(words) {
  const W = words.filter((w) => w.text && w.text.trim() && w.bbox).map((w) => ({
    s: w.text.replace(/mm[?²"”]+2?/g, "mm2").replace(/^(\d{1,2}x\d+(?:[.,]\d+)?mm)$/i, "$12").replace(/XLPP/g, "XLPE").replace(/[|]/g, "").trim(),   // OCR đọc mm² thành mm? / mm" / mm
    x: w.bbox.x0, x1: w.bbox.x1, y: (w.bbox.y0 + w.bbox.y1) / 2, h: w.bbox.y1 - w.bbox.y0,
  })).filter((w) => w.s);
  if (!W.length) return [];
  const hs = W.map((w) => w.h).sort((a, b) => a - b), H = hs[hs.length >> 1] || 20;
  // 1) mốc: các số (>= 2 số) cùng hàng
  const nums = W.filter((w) => NUMW.test(w.s) && /\d/.test(w.s)).sort((a, b) => a.y - b.y);
  const anchors = [];
  for (const n of nums) {
    let a = anchors.find((r) => Math.abs(r.y - n.y) <= H * 0.6);
    if (!a) anchors.push((a = { y: n.y, nums: [] }));
    a.nums.push(n);
    a.y = a.nums.reduce((t, k) => t + k.y, 0) / a.nums.length;
  }
  const rows = anchors.filter((a) => a.nums.length >= 2).sort((a, b) => a.y - b.y);
  for (const r of rows) {                     // số bên trái (STT) không phải cột số: trả về phần mô tả
    r.nums.sort((a, b) => a.x - b.x);
    const n = r.nums;                         // STT: cách xa cột SL hơn hẳn khoảng cách giữa các cột số
    if (n.length >= 3 && /^\d{1,3}$/.test(n[0].s) && n[1].x - n[0].x > 2.5 * Math.max(1, n[2].x - n[1].x)) r.lead = [n.shift()];
    else r.lead = [];
    r.minX = Math.min(...r.nums.map((n) => n.x));
  }
  const used = new Set(rows.flatMap((r) => r.nums.concat(r.lead)));
  rows.forEach((r) => (r.words = []));
  const gap = rows.length > 1 ? rows.slice(1).map((r, i) => r.y - rows[i].y).sort((a, b) => a - b)[(rows.length - 1) >> 1] : H * 3;
  const loose = [];
  for (const w of W) {
    if (used.has(w)) continue;
    let best = null, d = Infinity;
    for (const r of rows) { const dd = Math.abs(r.y - w.y); if (dd < d) { d = dd; best = r; } }
    if (best && d <= Math.max(H * 1.2, gap * 0.55) && w.x1 <= best.minX + H) best.words.push(w);
    else loose.push(w);
  }
  const out = [];
  for (const r of rows) {
    const desc = r.lead.map((n) => n.s).concat([""]).join(" ") + r.words.sort((a, b) => (Math.abs(a.y - b.y) > H * 0.6 ? a.y - b.y : a.x - b.x)).map((w) => w.s).join(" ");
    out.push({ y: r.y, t: (desc + " " + r.nums.sort((a, b) => a.x - b.x).map((n) => n.s).join(" ")).trim() });
  }
  const lrows = [];
  for (const w of loose.sort((a, b) => a.y - b.y)) {
    let l = lrows.find((r) => Math.abs(r.y - w.y) <= H * 0.6);
    if (!l) lrows.push((l = { y: w.y, ws: [] }));
    l.ws.push(w);
  }
  for (const l of lrows) out.push({ y: l.y, t: l.ws.sort((a, b) => a.x - b.x).map((w) => w.s).join(" ") });
  return out.sort((a, b) => a.y - b.y).map((o) => o.t.replace(/\s+/g, " ").trim()).filter(Boolean);
}

export async function pdfLines(bytes, pdfjs = null) {
  const P = pdfjs || (await lib());
  const doc = await P.getDocument({ data: bytes, isEvalSupported: false }).promise;
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const pg = await doc.getPage(i);
    const tc = await pg.getTextContent();
    pages.push(linesOf(tc.items));
  }
  await doc.destroy();
  return pages;
}

// ---- OCR cho trang scan (trình duyệt / task pane) ----
export const TESSERACT_CDN = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
let _tess = null;
function tess() {
  if (!_tess) _tess = new Promise((res, rej) => {
    if (globalThis.Tesseract) return res(globalThis.Tesseract);
    const sc = document.createElement("script");
    sc.src = TESSERACT_CDN; sc.onload = () => res(globalThis.Tesseract); sc.onerror = () => rej(new Error("Không tải được bộ OCR (Tesseract.js) – kiểm tra mạng"));
    document.head.appendChild(sc);
  });
  return _tess;
}
const flat = (data) => { const ws = []; for (const b of data.blocks || []) for (const p of b.paragraphs) for (const l of p.lines) for (const w of l.words) ws.push({ text: w.text, bbox: w.bbox, confidence: w.confidence }); return ws; };

// pages = kết quả pdfLines; trang rỗng (scan) được dựng ảnh (~300 dpi) rồi OCR 2 lượt: chữ (vie+eng) và chỉ chữ số.
// Trang OCR có dòng đầu "@@OCR" để dien_ncc.read_pdf_lines biết mà áp quy tắc đọc OCR.
export async function ocrScanPages(bytes, pages, onStatus = () => {}, pdfjs = null) {
  const scan = pages.map((p, i) => (p.length ? -1 : i)).filter((i) => i >= 0);
  if (!scan.length) return pages;
  const P = pdfjs || (await lib());
  const T = await tess();
  const doc = await P.getDocument({ data: bytes, isEvalSupported: false }).promise;
  onStatus("PDF scan: đang tải bộ OCR tiếng Việt (lần đầu ~15 MB)…");
  const wText = await T.createWorker("vie+eng");
  const wNum = await T.createWorker("eng");
  await wNum.setParameters({ tessedit_char_whitelist: "0123456789.,", tessedit_pageseg_mode: "11" });
  const out = pages.slice();
  try {
    for (const [k, i] of scan.entries()) {
      onStatus(`PDF scan: đang OCR trang ${i + 1} (${k + 1}/${scan.length})…`);
      const pg = await doc.getPage(i + 1);
      const vp0 = pg.getViewport({ scale: 1 });
      const vp = pg.getViewport({ scale: Math.min(4, 3300 / Math.max(vp0.width, vp0.height)) });
      const cv = document.createElement("canvas");
      cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height);
      const ctx = cv.getContext("2d");
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, cv.width, cv.height);
      await pg.render({ canvasContext: ctx, viewport: vp, intent: "print" }).promise;   // "print": không chờ requestAnimationFrame (pane ẩn vẫn chạy)
      const a = await wText.recognize(cv, {}, { blocks: true });
      const b = await wNum.recognize(cv, {}, { blocks: true });
      const lines = linesFromOcr(mergeOcr(flat(a.data), flat(b.data)));
      out[i] = lines.length ? ["@@OCR", ...lines] : [];
      cv.width = cv.height = 0;
    }
  } finally {
    await wText.terminate(); await wNum.terminate(); await doc.destroy();
  }
  return out;
}
