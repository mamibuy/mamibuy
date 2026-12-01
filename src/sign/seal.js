// 對方的印章圖：去背、裁掉空白、等比例放進固定大小的透明圖。全部在對方的裝置上做
export const sealFrom = async (file, [W, H], strength = 50) => {
  if (!/^image\/(png|jpeg|webp)$/.test(file.type)) throw new Error("請選 JPG 或 PNG 圖片");
  if (file.size > 30e6) throw new Error("圖片太大，請選 30 MB 以下的");
  let bmp;
  try { bmp = await createImageBitmap(file, { imageOrientation: "from-image" }); } catch { throw new Error("圖片讀不出來，請換一張"); }
  const k = Math.min(1, 1600 / Math.max(bmp.width, bmp.height)), w = Math.max(1, Math.round(bmp.width * k)), h = Math.max(1, Math.round(bmp.height * k));
  const c = document.createElement("canvas"), g = c.getContext("2d", { willReadFrequently: true });
  c.width = w; c.height = h; g.drawImage(bmp, 0, 0, w, h); bmp.close();
  const im = g.getImageData(0, 0, w, h), d = im.data;
  const low = (i) => Math.min(d[i], d[i + 1], d[i + 2]);
  // 分格估紙的亮度，手機拍的陰影才不會變成一片灰
  const N = 12, bg = new Float32Array(N * N);
  for (let by = 0; by < N; by++) for (let bx = 0; bx < N; bx++) {
    const v = [];
    for (let y = Math.floor(by * h / N); y < (by + 1) * h / N && y < h; y += 2) for (let x = Math.floor(bx * w / N); x < (bx + 1) * w / N && x < w; x += 2) { const i = (y * w + x) * 4; v.push(d[i + 3] < 128 ? 255 : low(i)); }
    v.sort((a, b) => a - b); bg[by * N + bx] = v.length ? v[Math.floor(v.length * 0.9)] : 255;
  }
  const paper = [...bg].sort((a, b) => a - b)[Math.floor(N * N * 0.6)];
  for (let i = 0; i < bg.length; i++) if (bg[i] < paper * 0.72) bg[i] = paper; // 整格都是印泥的不能當紙
  const at = (x, y) => { // 內插，格子交界才不會有線
    const fx = Math.min(N - 1, Math.max(0, x / w * N - 0.5)), fy = Math.min(N - 1, Math.max(0, y / h * N - 0.5)), x0 = Math.floor(fx), y0 = Math.floor(fy), x1 = Math.min(N - 1, x0 + 1), y1 = Math.min(N - 1, y0 + 1), tx = fx - x0, ty = fy - y0;
    return (bg[y0 * N + x0] * (1 - tx) + bg[y0 * N + x1] * tx) * (1 - ty) + (bg[y1 * N + x0] * (1 - tx) + bg[y1 * N + x1] * tx) * ty;
  };
  const from = 0.06 + (100 - strength) / 100 * 0.24, to = from + 0.22, row = new Uint32Array(h), col = new Uint32Array(w);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    const i = (y * w + x) * 4, p = at(x, y), a = Math.min(1, Math.max(0, ((p - low(i)) / p - from) / (to - from))) * d[i + 3] / 255;
    d[i + 3] = Math.round(a * 255);
    if (a > 0.5) { row[y]++; col[x]++; }
  }
  g.putImageData(im, 0, 0);
  const span = (a, min) => { let s = 0, e = a.length - 1; while (s < e && a[s] < min) s++; while (e > s && a[e] < min) e--; return [s, e + 1]; };
  const [x0, x1] = span(col, Math.max(2, h * 0.004)), [y0, y1] = span(row, Math.max(2, w * 0.004)), cw = x1 - x0, ch = y1 - y0;
  if (cw < 40 || ch < 40) throw new Error("圖裡找不到清楚的印章，請把印章蓋在白紙上，拍近一點再試");
  const o = document.createElement("canvas"); o.width = W; o.height = H;
  const s = Math.min(W / cw, H / ch), og = o.getContext("2d");
  og.imageSmoothingQuality = "high"; og.drawImage(c, x0, y0, cw, ch, (W - cw * s) / 2, (H - ch * s) / 2, cw * s, ch * s);
  return o;
};
