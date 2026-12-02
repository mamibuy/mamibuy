// 和 mini 檔案服務溝通、開 PDF。網址沒設＝服務還沒接上
export const FILES_URL = (import.meta.env.VITE_CONTRACT_FILES_URL || "").replace(/\/$/, "");
const sha256 = async (buf) => [...new Uint8Array(await crypto.subtle.digest("SHA-256", buf))].map(b => b.toString(16).padStart(2, "0")).join("");
const ask = async (supa, path, opt = {}, own = null) => {
  if (!FILES_URL) throw new Error("檔案服務還沒接上");
  const { data } = await supa.auth.getSession();
  const token = own || data?.session?.access_token;
  if (!token) throw new Error("請重新登入");
  let r;
  try { r = await fetch(FILES_URL + path, { ...opt, headers: { Authorization: `Bearer ${token}` } }); }
  catch (e) { if (e.name === "AbortError") throw e; throw new Error("連不到檔案服務，請稍後再試"); }
  if (!r.ok) throw new Error((await r.json().catch(() => null))?.error || `檔案服務錯誤（${r.status}）`);
  return r;
};
export const uploadPdf = async (supa, buf) => (await ask(supa, "/files", { method: "POST", body: new Blob([buf]) })).json();
export const fetchSlip = async (supa, id) => (await ask(supa, `/contracts/${id}/slip`)).blob();
// 用印完成的檔：指紋不合就不給
export const fetchStamped = async (supa, id, sha) => {
  const buf = await (await ask(supa, `/contracts/${id}/stamped`)).arrayBuffer();
  if (await sha256(buf) !== sha) throw new Error("下載到的檔案和登記的不一致，請重新整理");
  return new Blob([buf], { type: "application/pdf" });
};
export const fetchFinal = async (supa, id, sha) => {
  const buf = await (await ask(supa, `/contracts/${id}/final`)).arrayBuffer();
  if (await sha256(buf) !== sha) throw new Error("下載到的檔案和登記的不一致，請重新整理");
  return new Blob([buf], { type: "application/pdf" });
};
// 歸檔到 NAS；紙本要附掃描檔。NAS 沒連上時錯誤訊息是 NAS_OFFLINE
export const archiveContract = async (supa, id, buf) => (await ask(supa, `/contracts/${id}/archive`, { method: "POST", body: buf ? new Blob([buf]) : "" })).json();
export const archiveName = (c) => [String(c.archive_no || "").padStart(3, "0"), c.contract_no, c.title, c.counterparty].filter(Boolean).join("-").normalize("NFC").replace(/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/g, "").replace(/[\\/:*?"<>|]/g, "_").replace(/\s+/g, " ").trim() + ".pdf";
export const archiveDoc = async (supa, id, buf) => (await ask(supa, `/docs/${id}/archive`, { method: "POST", body: new Blob([buf]) })).json();
// 合約查詢：找 NAS 上的檔。找到多個時回 {many: [...]}，再帶 pick 指定
export const indexFile = async (supa, tab, row, pick) => { const r = await ask(supa, "/index/file", { method: "POST", body: JSON.stringify({ tab, row, ...(pick ? { pick } : {}) }) }); return r.headers.get("content-type")?.includes("pdf") ? { blob: await r.blob() } : r.json(); };
export const fetchLink = async (supa, id) => (await ask(supa, `/contracts/${id}/link`)).json();
// 對方的用印框：用負的編號當成印章，和我方的章共用同一套拖放
export const PARTY = { "-1": { kind: "大章", w: 30, h: 30 }, "-2": { kind: "小章", w: 18, h: 18 }, "-3": { kind: "簽名", w: 50, h: 20 } };
export const partySeals = (type) => Object.entries(PARTY).filter(([, x]) => (x.kind === "簽名") === (type === "自然人")).map(([id, x]) => ({ id: Number(id), width_mm: x.w, height_mm: x.h }));
export const toMarks = (list) => (list || []).map(({ kind, ...m }) => ({ ...m, seal_id: Number(Object.keys(PARTY).find(k => PARTY[k].kind === kind)) }));
export const fromMarks = (list) => list.map(({ seal_id, ...m }) => ({ ...m, kind: PARTY[seal_id].kind }));
// 電子用印：用密碼換一張新的登入憑證（密碼只送 Supabase，不經過 mini），用完立刻登出那一張，不影響現在的登入
export const pressSeal = async (supa, c, seal_id, password) => {
  const email = (await supa.auth.getSession()).data?.session?.user?.email;
  if (!email) throw new Error("請重新登入");
  const api = (path, token, body) => fetch(supa.supabaseUrl + path, { method: "POST", headers: { apikey: supa.supabaseKey, "Content-Type": "application/json", ...(token ? { Authorization: `Bearer ${token}` } : {}) }, body: JSON.stringify(body) });
  let r;
  try { r = await api("/auth/v1/token?grant_type=password", null, { email, password }); } catch { throw new Error("連不到登入系統，請稍後再試"); }
  const t = (await r.json().catch(() => null))?.access_token;
  if (!r.ok || !t) throw new Error(r.status === 429 ? "嘗試太多次，請稍後再試" : "密碼不對");
  try { return await (await ask(supa, `/contracts/${c.id}/stamp`, { method: "POST", body: JSON.stringify({ rev: c.rev, seal_id }) }, t)).json(); }
  finally { api("/auth/v1/logout?scope=local", t, {}).catch(() => {}); }
};
// 下載後在瀏覽器再算一次指紋，和合約上登記的不同就不給看
export const fetchContract = async (supa, c, signal) => {
  const buf = await (await ask(supa, `/contracts/${c.id}/file`, { signal })).arrayBuffer();
  if (await sha256(buf) !== c.file_sha256) throw new Error("下載到的檔案和這份合約登記的不一致，請重新整理");
  return buf;
};
let lib;
export const openPdf = async (buf) => {
  lib ||= Promise.all([import("pdfjs-dist"), import("pdfjs-dist/build/pdf.worker.min.mjs?url")]).then(([p, w]) => { p.GlobalWorkerOptions.workerSrc = w.default; return p; });
  const p = await lib, base = new URL("pdfjs/", document.baseURI).href;
  return p.getDocument({ data: new Uint8Array(buf.slice(0)), isEvalSupported: false, cMapUrl: base + "cmaps/", cMapPacked: true, standardFontDataUrl: base + "standard_fonts/" }).promise;
};
// JPG／PNG → A4 PDF。長寬比要接近 A4、短邊至少 1240 px（150 dpi），不符合就擋，不會偷偷縮放變形
export const imagesToPdf = async (files) => {
  const { PDFDocument } = await import("pdf-lib");
  const doc = await PDFDocument.create();
  for (const f of files) {
    const bytes = await f.arrayBuffer();
    let img;
    try { img = f.type === "image/png" ? await doc.embedPng(bytes) : await doc.embedJpg(bytes); } catch { throw new Error(`${f.name} 讀不出來`); }
    const land = img.width > img.height, [s, l] = land ? [img.height, img.width] : [img.width, img.height];
    if (Math.abs(l / s - 297 / 210) > (297 / 210) * 0.02) throw new Error(`${f.name} 的長寬比不是 A4`);
    if (s < 1240) throw new Error(`${f.name} 解析度不足 150 dpi（短邊要 1240 px 以上）`);
    if (f.type === "image/jpeg") {
      // 手機照片常靠 EXIF 轉向，直接放進 PDF 會躺著
      const bmp = await createImageBitmap(f, { imageOrientation: "from-image" });
      const turned = (bmp.width > bmp.height) !== land; bmp.close();
      if (turned) throw new Error(`${f.name} 的方向是靠相片資訊旋轉的，請改用掃描檔或先轉正再存檔`);
    }
    const page = doc.addPage(land ? [841.89, 595.28] : [595.28, 841.89]);
    page.drawImage(img, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() });
  }
  return (await doc.save()).buffer;
};
