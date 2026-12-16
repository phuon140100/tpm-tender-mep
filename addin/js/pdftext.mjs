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
