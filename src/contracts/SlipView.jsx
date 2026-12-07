import { useEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import { openPdf } from "./files.js";

// 用印單預覽：下載 PDF、列印申請單。列印印的是畫好的頁面圖（約 220 dpi），手機和電腦都一樣，不靠瀏覽器的 PDF 外掛。
const CSS = `
.sv{position:fixed;inset:0;z-index:2000;background:#3a3a44;display:flex;flex-direction:column}
.sv-bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;padding:12px 16px;background:#fff;border-bottom:1px solid #ddd}
.sv-bar button{min-height:44px;padding:0 18px;border-radius:10px;border:1px solid #ccc;background:#fff;color:#333;font:inherit;font-size:15px;cursor:pointer;white-space:nowrap}
.sv-bar .go{background:#1a1a2e;border-color:#1a1a2e;color:#fff}.sv-bar .x{margin-left:auto}.sv-bar button:disabled{opacity:.4;cursor:default}
.sv-bar button:focus-visible{outline:3px solid #E07C7C;outline-offset:1px}
.sv-note{padding:12px 16px;background:#FFF7E6;color:#8A4B00;font-size:15px;font-weight:600;line-height:1.6;border-bottom:1px solid #F3D9A8}
.sv-pages{flex:1;overflow:auto;padding:16px;text-align:center;color:#fff;overscroll-behavior:contain}
.sv-pages img{display:block;width:100%;max-width:800px;margin:0 auto 16px;background:#fff}
@media print{@page{size:A4;margin:0}html,body{margin:0!important;padding:0!important;height:auto!important;overflow:visible!important;background:#fff!important}body>*:not(.sv){display:none!important}
.sv{position:static;display:block;background:#fff}.sv-bar,.sv-note{display:none}.sv-pages{overflow:visible;padding:0}
.sv-pages img{width:210mm;max-width:none;height:296mm;margin:0;break-inside:avoid;break-after:page}.sv-pages img:last-child{break-after:auto}}
`;
export default function SlipView({ blob, name, note, onClose }) {
  const [pages, setPages] = useState(null), [error, setError] = useState("");
  const first = useRef(null), root = useRef(null);
  useEffect(() => {
    let live = true, doc; const urls = [];
    (async () => {
      doc = await openPdf(await blob.arrayBuffer());
      const out = [];
      for (let i = 1; i <= doc.numPages && live; i++) {
        const p = await doc.getPage(i), v = p.getViewport({ scale: 220 / 72 }), c = document.createElement("canvas");
        c.width = v.width; c.height = v.height;
        await p.render({ canvasContext: c.getContext("2d"), viewport: v }).promise;
        const b = await new Promise(r => c.toBlob(r, "image/png")), u = URL.createObjectURL(b);
        c.width = 0; urls.push(u);
        const img = new Image(); img.src = u; await img.decode(); // 列印前圖一定已經在
        out.push(u);
      }
      if (live) setPages(out);
    })().catch(() => live && setError("用印單打不開，請改用下載 PDF")).finally(() => { if (!live) urls.forEach(URL.revokeObjectURL); });
    return () => { live = false; doc?.destroy(); urls.forEach(u => URL.revokeObjectURL(u)); };
  }, [blob]);
  useEffect(() => { const back = document.activeElement, o = document.body.style.overflow; document.body.style.overflow = "hidden"; first.current?.focus(); return () => { document.body.style.overflow = o; back?.focus?.(); }; }, []);
  const key = (e) => {
    if (e.key === "Escape") { e.stopPropagation(); onClose(); }
    if (e.key !== "Tab") return;
    const b = [...root.current.querySelectorAll("button:not(:disabled)")], i = b.indexOf(document.activeElement);
    e.preventDefault(); b[(i + (e.shiftKey ? b.length - 1 : 1)) % b.length]?.focus();
  };
  const download = () => {
    const u = URL.createObjectURL(blob), a = Object.assign(document.createElement("a"), { href: u, download: name });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000);
  };
  const print = () => { const t = document.title; document.title = name.replace(/\.pdf$/, ""); window.print(); document.title = t; };
  return createPortal(
    <div className="sv" ref={root} role="dialog" aria-modal="true" aria-label="用印單" onKeyDown={key}>
      <style>{CSS}</style>
      <div className="sv-bar">
        <button ref={first} className="go" onClick={download}>下載 PDF</button>
        <button disabled={!pages} onClick={print}>列印申請單</button>
        <button className="x" onClick={onClose}>關閉</button>
      </div>
      {note && <div className="sv-note" role="status">{note}</div>}
      <div className="sv-pages">{error || (!pages ? "開啟中⋯" : pages.map((u, i) => <img key={u} src={u} alt={`用印單第 ${i + 1} 頁`} />))}</div>
    </div>, document.body);
}
