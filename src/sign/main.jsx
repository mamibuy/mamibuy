import { useEffect, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import { FILES_URL, openPdf } from "../contracts/files.js";
import { sealFrom } from "./seal.js";

// 對方簽署頁。憑網址 # 後面的專屬連結，不用登入；連結不會送到網站主機，只放在 Authorization 給檔案服務
const CSS = `
*{box-sizing:border-box}body{margin:0;background:#F4F4F7;color:#1a1a2e;font:16px/1.7 system-ui,-apple-system,"PingFang TC","Microsoft JhengHei",sans-serif}
.w{max-width:860px;margin:0 auto;padding:0 16px 120px}header{padding:28px 0 18px}h1{font-size:24px;margin:0 0 6px;overflow-wrap:anywhere;line-height:1.4}h2{font-size:18px;margin:0 0 12px}
.c{background:#fff;border:1px solid #E6E6EC;border-radius:14px;padding:22px;margin-bottom:18px}.h{color:#62626e;font-size:15px;margin:0 0 12px}.e{color:#B42318;font-size:15px;margin:8px 0 0}
dl{display:grid;grid-template-columns:max-content 1fr;gap:4px 16px;margin:0;font-size:15px}dt{color:#62626e}dd{margin:0;overflow-wrap:anywhere}
.pg{position:relative;background:#fff;border:1px solid #ddd;margin:0 auto 14px;line-height:0}.pg canvas{position:absolute;inset:0;width:100%;height:100%}
.m{position:absolute;transform:translate(-50%,-50%);border:2px dashed #15803D;background:rgba(21,128,61,.08);color:#15803D;font-size:12px;line-height:1.2;display:flex;align-items:center;justify-content:center;overflow:hidden}.m.f{border-color:transparent;background:none}.m img{width:100%;height:100%}
label.f{display:block;margin-bottom:14px}label.f b{display:block;font-size:15px;margin-bottom:6px}input[type=text],textarea{width:100%;min-height:48px;border:1px solid #CFCFD8;border-radius:10px;padding:10px 12px;font:inherit;background:#fff;color:inherit}
:focus-visible{outline:3px solid #86B7FE;outline-offset:1px}
button,.up{min-height:48px;padding:0 20px;border-radius:10px;border:1px solid #CFCFD8;background:#fff;color:#1a1a2e;font:inherit;font-weight:600;cursor:pointer}button.go{background:#15803D;border-color:#15803D;color:#fff}button.no{color:#B42318}button:disabled{opacity:.45;cursor:not-allowed}
.r{display:flex;flex-wrap:wrap;gap:10px;align-items:center}.up{display:inline-flex;align-items:center;position:relative}.up input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%}.up:focus-within{outline:3px solid #86B7FE}
.s{display:grid;grid-template-columns:150px 1fr;gap:18px;align-items:center;padding:14px 0;border-top:1px solid #EEE}.s:first-of-type{border:0}.pv{width:150px;height:150px;border:1px solid #ddd;border-radius:8px;background:repeating-conic-gradient(#f1f1f1 0 25%,#fff 0 50%) 0/18px 18px;display:flex;align-items:center;justify-content:center;color:#888;font-size:14px}.pv img{width:100%;height:100%;object-fit:contain}
input[type=range]{width:100%;max-width:260px;display:block}
.pad{width:100%;aspect-ratio:2.5;border:2px dashed #15803D;border-radius:10px;background:#fff;touch-action:none;display:block;cursor:crosshair;user-select:none;-webkit-user-select:none}
.k{display:flex;gap:12px;align-items:flex-start;cursor:pointer;margin:6px 0 16px}.k input{width:22px;height:22px;margin:3px 0 0;flex:none;accent-color:#15803D}
@media(max-width:560px){.c{padding:18px 16px}.s{grid-template-columns:100px 1fr;gap:14px}.pv{width:100px;height:100px}button.go{width:100%}}
`;
const token = location.hash.slice(1), when = (t) => new Date(t).toLocaleString("zh-TW", { timeZone: "Asia/Taipei", hour12: false, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" });
const ask = async (path, body) => {
  let r;
  try { r = await fetch(FILES_URL + "/p/" + path, { method: body ? "POST" : "GET", headers: { Authorization: `Bearer ${token}` }, ...(body ? { body: new Blob([JSON.stringify(body)]) } : {}) }); } catch { throw new Error("連不到系統，請檢查網路後再試"); }
  if (!r.ok) throw new Error((await r.json().catch(() => null))?.error || `系統錯誤（${r.status}）`);
  return r;
};
// 下載檔名跟 NAS 歸檔一樣：流水號-合約編號-合約名稱-對象_我方用印／雙方用印
const pdfName = (archive, no, title, who, kind) => [archive ? String(archive).padStart(3, "0") : "", no, title, who].filter(Boolean).join("-").normalize("NFC").replace(/[\\/:*?"<>|\u0000-\u001f\u007f]/g, "_").replace(/\s+/g, " ").trim().slice(0, 120) + `_${kind}.pdf`;
const hash = async (b) => [...new Uint8Array(await crypto.subtle.digest("SHA-256", b))].map(x => x.toString(16).padStart(2, "0")).join("");

function Page({ doc, n, marks, size, urls }) {
  const cv = useRef(null), box = useRef(null);
  const [v, setV] = useState(null);
  useEffect(() => { // 捲到附近才畫，200 頁也不會把手機記憶體吃光
    let live = true, task, vp;
    const o = new IntersectionObserver(async ([e]) => {
      if (!live || !vp || !cv.current) return;
      if (!e.isIntersecting) { task?.cancel(); task = null; cv.current.width = 0; return; }
      if (task) return;
      const p = await doc.getPage(n); if (!live) return;
      const s = p.getViewport({ scale: Math.min(2, 1500 / vp.width) }); cv.current.width = s.width; cv.current.height = s.height;
      task = p.render({ canvasContext: cv.current.getContext("2d"), viewport: s }); task.promise.catch(() => {});
    }, { rootMargin: "900px" });
    doc.getPage(n).then(p => { if (!live) return; vp = p.getViewport({ scale: 1 }); setV({ w: vp.width * 25.4 / 72, h: vp.height * 25.4 / 72 }); o.observe(box.current); });
    return () => { live = false; o.disconnect(); task?.cancel(); };
  }, [doc, n]);
  return <div className="pg" ref={box} style={{ aspectRatio: v ? `${v.w}/${v.h}` : "210/297" }}><canvas ref={cv} role="img" aria-label={`合約第 ${n} 頁`} />
    {v && marks.filter(m => m.page === n).map((m, i) => { const [w, h] = size[m.kind]; return <div key={i} className={urls[m.kind] ? "m f" : "m"} style={{ left: `${m.x_mm / v.w * 100}%`, top: `${m.y_mm / v.h * 100}%`, width: `${w / v.w * 100}%`, height: `${h / v.h * 100}%`, transform: `translate(-50%,-50%) rotate(${m.rotate || 0}deg)` }}>{urls[m.kind] ? <img src={urls[m.kind]} alt="" /> : m.kind}</div>; })}</div>;
}
function Upload({ kind, px, onImage }) {
  const [file, setFile] = useState(null), [k, setK] = useState(50), [err, setErr] = useState(""), [url, setUrl] = useState("");
  useEffect(() => {
    if (!file) return; let live = true; setErr("");
    const t = setTimeout(() => sealFrom(file, px, k).then(c => { if (!live) return; const u = c.toDataURL("image/png"); setUrl(u); onImage(kind, u); }).catch(e => { if (!live) return; setErr(e.message); setUrl(""); onImage(kind, null); }), 120);
    return () => { live = false; clearTimeout(t); };
  }, [file, k]);
  return <div className="s"><div className="pv">{url ? <img src={url} alt={`${kind}預覽`} /> : kind}</div><div>
    <b>{kind}</b><div className="r" style={{ margin: "6px 0 10px" }}><span className="up">{file ? "換一張" : "上傳圖片"}<input type="file" accept="image/png,image/jpeg,image/webp" aria-label={`上傳${kind}`} onChange={e => { if (e.target.files[0]) { setFile(e.target.files[0]); setK(50); } e.target.value = ""; }} /></span></div>
    {url && <label style={{ fontSize: 14, color: "#62626e" }}>印章濃淡<input type="range" min="0" max="100" value={k} onChange={e => setK(+e.target.value)} /></label>}
    {err && <p className="e" role="alert">{err}</p>}</div></div>;
}
function Pad({ px: [W, H], onImage }) {
  const cv = useRef(null), st = useRef([]), cur = useRef(null);
  const [n, setN] = useState(0);
  const draw = () => { const g = cv.current.getContext("2d"); g.clearRect(0, 0, W, H); g.strokeStyle = g.fillStyle = "#12125c"; g.lineWidth = 9; g.lineCap = g.lineJoin = "round";
    for (const s of st.current) { g.beginPath(); if (s.length === 1) { g.arc(...s[0], 4.5, 0, 7); g.fill(); continue; } g.moveTo(...s[0]); for (let i = 1; i < s.length - 1; i++) g.quadraticCurveTo(...s[i], (s[i][0] + s[i + 1][0]) / 2, (s[i][1] + s[i + 1][1]) / 2); g.lineTo(...s[s.length - 1]); g.stroke(); } };
  const at = (e) => { const r = cv.current.getBoundingClientRect(); return [(e.clientX - r.left) / r.width * W, (e.clientY - r.top) / r.height * H]; };
  const end = () => { if (!cur.current) return; cur.current = null; setN(st.current.length); onImage("簽名", st.current.length ? cv.current.toDataURL("image/png") : null); };
  const redo = (a) => { st.current = a; draw(); setN(a.length); onImage("簽名", a.length ? cv.current.toDataURL("image/png") : null); };
  return <div><canvas ref={cv} className="pad" width={W} height={H} role="img" aria-label="手寫簽名區，請用手指、觸控筆或滑鼠簽名" onContextMenu={e => e.preventDefault()}
    onPointerDown={e => { if (cur.current !== null || e.button > 0) return; e.preventDefault(); e.currentTarget.setPointerCapture(e.pointerId); cur.current = e.pointerId; st.current = [...st.current, [at(e)]]; draw(); }}
    onPointerMove={e => { if (cur.current !== e.pointerId) return; const l = st.current[st.current.length - 1], p = at(e), q = l[l.length - 1]; if (Math.hypot(p[0] - q[0], p[1] - q[1]) > 2) { l.push(p); draw(); } }} onPointerUp={e => cur.current === e.pointerId && end()} onPointerCancel={e => cur.current === e.pointerId && end()} />
    <div className="r" style={{ marginTop: 10 }}><button type="button" disabled={!n} onClick={() => redo(st.current.slice(0, -1))}>退一筆</button><button type="button" disabled={!n} onClick={() => redo([])}>清除重簽</button></div></div>;
}
// 丙：對方印出來蓋章後回傳。照片放進 A4 頁面（不要求剛好 A4 比例），PDF 直接送
const toPdf = async (fs) => {
  if (fs.length === 1 && fs[0].type === "application/pdf") return fs[0].arrayBuffer();
  if (!fs.every(f => ["image/jpeg", "image/png"].includes(f.type))) throw new Error("請選一個 PDF，或一到多張 JPG／PNG 照片");
  const { PDFDocument } = await import("pdf-lib"), doc = await PDFDocument.create(), A4 = [595.28, 841.89];
  for (const f of fs) {
    const bmp = await createImageBitmap(f, { imageOrientation: "from-image" }).catch(() => { throw new Error(`${f.name} 讀不出來`); });
    if (Math.min(bmp.width, bmp.height) < 1000) throw new Error(`${f.name} 太模糊，請用掃描或拉近一點拍（短邊要 1000 px 以上）`);
    const cv = document.createElement("canvas"); cv.width = bmp.width; cv.height = bmp.height; cv.getContext("2d").drawImage(bmp, 0, 0);
    const jpg = await new Promise(r => cv.toBlob(r, "image/jpeg", 0.85)), img = await doc.embedJpg(await jpg.arrayBuffer());
    const [W, H] = bmp.width > bmp.height ? [A4[1], A4[0]] : A4, k = Math.min(W / img.width, H / img.height), pg = doc.addPage([W, H]);
    pg.drawImage(img, { x: (W - img.width * k) / 2, y: (H - img.height * k) / 2, width: img.width * k, height: img.height * k });
  }
  return (await doc.save()).buffer;
};
const b64 = (buf) => new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(",")[1]); r.onerror = () => no(new Error("檔案讀取失敗")); r.readAsDataURL(new Blob([buf])); });
function Back({ info, buf, doc, reload }) {
  const [name, setName] = useState(""), [file, setFile] = useState(null), [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const done = info.status === "已簽";
  const save = (b, n) => { const u = URL.createObjectURL(new Blob([b], { type: "application/pdf" })), a = Object.assign(document.createElement("a"), { href: u, download: n }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); };
  const pick = async (e) => {
    const fs = [...(e.target.files || [])]; e.target.value = ""; if (!fs.length) return;
    setMsg(""); setBusy(true);
    try { const b = await toPdf(fs); if (b.byteLength > 25e6) throw new Error("檔案超過 25 MB，請降低掃描解析度再試"); setFile({ buf: b, name: fs.length === 1 ? fs[0].name : `${fs.length} 張照片` }); }
    catch (err) { setFile(null); setMsg(err.message); } finally { setBusy(false); }
  };
  const send = async () => {
    if (!confirm("送出後就完成回傳，不能再換檔案。確定送出？")) return;
    setBusy(true); setMsg("");
    try { await ask("upload", { name, sha256: info.sha256, pdf: await b64(file.buf) }); await reload(); window.scrollTo(0, 0); } catch (e) { setMsg(e.message); } finally { setBusy(false); }
  };
  return <div className="w">
    <header><h1>{info.title}</h1><dl><dt>合約編號</dt><dd>{info.no}</dd><dt>我方</dt><dd>{info.company}（已用印）</dd><dt>貴方</dt><dd>{info.party.name}</dd>{info.open && <><dt>回傳期限</dt><dd>{when(info.expires_at)}</dd></>}</dl></header>
    {done && <div className="c" style={{ borderColor: "#15803D" }}><h2 style={{ color: "#15803D" }}>已收到回傳的合約</h2><p className="h">{when(info.signed_at)} 收到，承辦人會完成歸檔。這個連結 30 天後會失效。</p><button className="go" onClick={() => save(buf, pdfName(info.archive, info.no, info.title, info.who, "雙方用印"))}>下載您回傳的檔案</button></div>}
    {info.status === "等待" && !info.open && <div className="c"><h2>現在暫停回傳</h2><p className="h" style={{ margin: 0 }}>請稍後再試，或聯絡承辦人。</p></div>}
    {info.open && <div className="c"><h2>一、下載合約，印出來蓋章</h2><p className="h">我方已經用印。請下載 PDF 印出來，在貴方的位置蓋章或簽名。</p><button onClick={() => save(buf, pdfName(info.archive, info.no, info.title, info.who, "我方用印"))}>下載 PDF（{doc.numPages} 頁）</button></div>}
    {info.open && <div className="c"><h2>二、掃描或拍照後上傳</h2>
      <p className="h">每一頁都要上傳。掃描成一個 PDF 最清楚；用手機拍請從正上方拍、整頁入鏡，可以一次選多張照片，依選取順序排成頁。</p>
      <div className="r" style={{ marginBottom: 14 }}><span className="up">{file ? "換檔案" : "選擇檔案"}<input type="file" accept="application/pdf,image/jpeg,image/png" multiple disabled={busy} aria-label="選擇回傳的合約檔" onChange={pick} /></span>{file && <span className="h" style={{ margin: 0 }}>{file.name}</span>}</div>
      <label className="f"><b>上傳人姓名</b><input type="text" maxLength={50} autoComplete="name" value={name} onChange={e => setName(e.target.value)} /></label>
      {msg && <p className="e" role="alert" style={{ marginBottom: 12 }}>{msg}</p>}
      <button className="go" disabled={busy || !file || !name.trim()} onClick={send}>{busy ? "處理中⋯" : "送出回傳"}</button></div>}
  </div>;
}
function App() {
  const [info, setInfo] = useState(null), [doc, setDoc] = useState(null), [buf, setBuf] = useState(null), [err, setErr] = useState(""), [msg, setMsg] = useState("");
  const [urls, setUrls] = useState({}), [v, setV] = useState({ name: "", title: "", agree: false, reason: "" }), [busy, setBusy] = useState(false), [rej, setRej] = useState(false);
  const lock = useRef(false);
  const load = async () => {
    try {
      if (!/^\d+\.[0-9a-f]{32}\.[0-9a-f]{32}$/.test(token)) throw new Error("連結不完整，請確認有沒有複製完整");
      const i = await (await ask("info")).json(), b = await (await ask("file")).arrayBuffer();
      if (await hash(b) !== i.sha256) throw new Error("合約檔和登記的不一致，請重新整理");
      setInfo(i); setBuf(b); setDoc(await openPdf(b)); setErr("");
    } catch (e) { setErr(e.message); }
  };
  useEffect(() => { load(); }, []);
  const image = (k, u) => setUrls(x => ({ ...x, [k]: u }));
  if (err) return <div className="w"><header><h1>合約</h1></header><div className="c" role="alert"><p style={{ margin: 0 }}>{err}</p></div></div>;
  if (!info || !doc) return <div className="w"><header><h1>合約</h1></header><div className="c">載入中⋯</div></div>;
  if (info.party.mode === "丙") return <Back info={info} buf={buf} doc={doc} reload={load} />;
  const party = info.party, law = party.type === "法人", kinds = [...new Set(party.marks.map(m => m.kind))], signed = info.status === "已簽";
  const lack = [...kinds.filter(k => !urls[k]).map(k => k === "簽名" ? "簽名" : k), ...(!v.name.trim() ? ["簽署人姓名"] : []), ...(law && !v.title.trim() ? ["職稱"] : []), ...(!v.agree ? ["勾選同意"] : [])];
  const act = async (path, body) => {
    if (lock.current) return; lock.current = true; setBusy(true); setMsg("");
    try { await ask(path, body); setRej(false); await load(); window.scrollTo(0, 0); } catch (e) { setMsg(e.message); } finally { lock.current = false; setBusy(false); }
  };
  const save = () => { const u = URL.createObjectURL(new Blob([buf], { type: "application/pdf" })), a = Object.assign(document.createElement("a"), { href: u, download: pdfName(info.archive, info.no, info.title, info.who, signed ? "雙方用印" : "我方用印") }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); };
  return <div className="w">
    <header><h1>{info.title}</h1><dl><dt>合約編號</dt><dd>{info.no}</dd><dt>我方</dt><dd>{info.company}（已用印）</dd><dt>貴方</dt><dd>{party.name}（{party.type}）</dd>{info.open && <><dt>簽署期限</dt><dd>{when(info.expires_at)}</dd></>}</dl></header>
    {signed && <div className="c" style={{ borderColor: "#15803D" }}><h2 style={{ color: "#15803D" }}>簽署完成</h2><p className="h">{when(info.signed_at)} 完成。請下載保存，這個連結 30 天後會失效。</p><button className="go" onClick={save}>下載雙方用印完成的 PDF</button></div>}
    {info.status === "拒簽" && <div className="c"><h2>已回報拒簽</h2><p className="h" style={{ margin: 0 }}>承辦人會收到通知，並與您聯絡。</p></div>}
    {info.status === "等待" && !info.open && <div className="c"><h2>現在暫停簽署</h2><p className="h" style={{ margin: 0 }}>請稍後再試，或聯絡承辦人。</p></div>}
    <div className="c"><div className="r" style={{ justifyContent: "space-between", marginBottom: 12 }}><h2 style={{ margin: 0 }}>{info.open ? "一、看合約" : "合約"}（{doc.numPages} 頁）</h2>{!signed && <button onClick={save}>下載 PDF</button>}</div>
      {info.open && <p className="h">綠色虛線框是貴方{law ? "蓋章" : "簽名"}的位置，{law ? "上傳" : "簽名"}後會顯示在框裡。</p>}
      {Array.from({ length: doc.numPages }, (_, i) => <Page key={info.sha256 + i} doc={doc} n={i + 1} marks={info.open ? party.marks : []} size={info.size} urls={urls} />)}</div>
    {info.open && <>
      <div className="c"><h2>二、{law ? "上傳印章" : "手寫簽名"}</h2>
        {law ? <><p className="h">把印章清楚蓋在白紙上，掃描或用手機從正上方拍，系統會自動去背。圖片只在您的裝置上處理，送出後才上傳。</p>{kinds.map(k => <Upload key={k} kind={k} px={info.size[k].slice(2)} onImage={image} />)}</>
          : <><p className="h">請在框裡簽全名。</p><Pad px={info.size["簽名"].slice(2)} onImage={image} /></>}</div>
      <div className="c"><h2>三、確認送出</h2>
        <label className="f"><b>簽署人姓名</b><input type="text" maxLength={50} autoComplete="name" value={v.name} onChange={e => setV({ ...v, name: e.target.value })} /></label>
        {law && <label className="f"><b>職稱</b><input type="text" maxLength={50} value={v.title} onChange={e => setV({ ...v, title: e.target.value })} /></label>}
        <label className="k"><input type="checkbox" checked={v.agree} onChange={e => setV({ ...v, agree: e.target.checked })} /><span>{info.consent}系統會記錄簽署時間與 IP，並印在完成檔的紀錄頁。</span></label>
        {lack.length > 0 && <p className="h" aria-live="polite">還缺：{lack.join("、")}</p>}
        {msg && !rej && <p className="e" role="alert" style={{ marginBottom: 12 }}>{msg}</p>}
        <div className="r"><button className="go" disabled={busy || lack.length > 0} onClick={() => confirm("送出後合約就完成簽署，不能取消。確定送出？") && act("sign", { name: v.name, title: v.title, agree: true, sha256: info.sha256, images: Object.fromEntries(kinds.map(k => [k, urls[k].split(",")[1]])) })}>{busy ? "處理中⋯" : law ? "確認用印" : "確認簽署"}</button>
          <button className="no" disabled={busy} onClick={() => { setMsg(""); setRej(!rej); }}>我不同意簽署</button></div>
        {rej && <div style={{ marginTop: 18, borderTop: "1px solid #EEE", paddingTop: 16 }}><label className="f"><b>不同意的原因</b><textarea rows={3} maxLength={500} value={v.reason} onChange={e => setV({ ...v, reason: e.target.value })} /></label>{!v.name.trim() && <p className="h">請先填上面的簽署人姓名。</p>}{msg && <p className="e" role="alert" style={{ marginBottom: 12 }}>{msg}</p>}<button className="no" disabled={busy || !v.name.trim() || !v.reason.trim()} onClick={() => act("reject", { name: v.name, title: v.title, reason: v.reason })}>送出拒簽</button></div>}
      </div></>}
  </div>;
}
createRoot(document.getElementById("root")).render(<><style>{CSS}</style><App /></>);
