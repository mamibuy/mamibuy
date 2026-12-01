import { useEffect, useRef, useState } from "react";
import { openPdf } from "./files.js";

// 看 PDF＋印章位置。座標存公釐、印章中心、頁面左上角為原點；大小永遠用印章實際尺寸，和螢幕縮放無關。
// 有 onChange＝可以編輯：點頁面放章、拖曳移動。
const B = { border: "1px solid #ddd", background: "#fff", color: "#444", padding: "6px 12px", borderRadius: 8, cursor: "pointer", fontSize: 13, whiteSpace: "nowrap" };
const MM = 25.4 / 72;
const round = (n) => Math.round(n * 10) / 10;
const clamp = (n, max) => round(Math.min(Math.max(n, 0), max));

export default function PdfMarks({ buf, marks, seals, sealName, onChange, onReady }) {
  const [doc, setDoc] = useState(null);
  const [error, setError] = useState("");
  const [page, setPage] = useState(1);
  const [size, setSize] = useState(null); // 這頁幾公釐
  const [pick, setPick] = useState(null); // 要放哪顆章
  const [sel, setSel] = useState(null);   // 選到第幾個框
  const canvas = useRef(null), box = useRef(null), drag = useRef(null);

  useEffect(() => {
    let live = true, d;
    setDoc(null); setError(""); setPage(1); setSize(null); setSel(null);
    openPdf(buf).then(x => { d = x; if (live) setDoc(x); else x.destroy(); }).catch(() => live && setError("PDF 打不開"));
    return () => { live = false; d?.destroy(); };
  }, [buf]);
  useEffect(() => {
    if (!doc) return;
    let live = true, task;
    setSize(null);
    (async () => {
      const p = await doc.getPage(page);
      if (!live) return;
      const v = p.getViewport({ scale: 1 });
      const scale = Math.min(2, 1600 / v.width), view = p.getViewport({ scale });
      const c = canvas.current;
      c.width = view.width; c.height = view.height;
      task = p.render({ canvasContext: c.getContext("2d"), viewport: view });
      await task.promise;
      if (!live) return;
      setSize({ w: v.width * MM, h: v.height * MM });
      onReady?.();
    })().catch(e => { if (live && e?.name !== "RenderingCancelledException") setError(`第 ${page} 頁畫不出來`); });
    return () => { live = false; task?.cancel(); };
  }, [doc, page]);

  const list = marks || [];
  const edit = !!onChange;
  const at = (e) => { const r = box.current.getBoundingClientRect(); return [(e.clientX - r.left) / r.width * size.w, (e.clientY - r.top) / r.height * size.h]; };
  const put = (i, p) => onChange(list.map((m, j) => j === i ? { ...m, ...p } : m));
  const place = (e) => {
    if (!edit || !size) return;
    if (!pick || !seals.some(s => s.id === pick)) { setSel(null); return; }
    const [x, y] = at(e);
    onChange([...list, { page, seal_id: pick, x_mm: clamp(x, size.w), y_mm: clamp(y, size.h), rotate: 0 }]);
    setSel(list.length); setPick(null);
  };
  const down = (e, i) => {
    if (!edit) return;
    e.stopPropagation(); setSel(i);
    const [x, y] = at(e);
    drag.current = { i, dx: list[i].x_mm - x, dy: list[i].y_mm - y };
    e.currentTarget.setPointerCapture(e.pointerId);
  };
  const move = (e) => {
    const d = drag.current;
    if (!d || !size) return;
    const [x, y] = at(e);
    put(d.i, { x_mm: clamp(x + d.dx, size.w), y_mm: clamp(y + d.dy, size.h) });
  };
  const key = (e, i) => {
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (!edit || !d || !size) return;
    e.preventDefault();
    put(i, { x_mm: clamp(list[i].x_mm + d[0], size.w), y_mm: clamp(list[i].y_mm + d[1], size.h) });
  };
  if (error) return <div style={{ color: "#C33", fontSize: 14 }}>{error}</div>;
  if (!doc) return <div style={{ color: "#888", fontSize: 14 }}>開啟 PDF⋯</div>;
  const cur = sel !== null ? list[sel] : null;
  return (
    <div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginBottom: 8 }}>
        <button type="button" style={B} disabled={page <= 1} onClick={() => { setPage(page - 1); setSel(null); }}>上一頁</button>
        <span style={{ fontSize: 13 }}>{page} / {doc.numPages}</span>
        <button type="button" style={B} disabled={page >= doc.numPages} onClick={() => { setPage(page + 1); setSel(null); }}>下一頁</button>
        {edit && seals.map(s => <button type="button" key={s.id} aria-pressed={pick === s.id} style={{ ...B, ...(pick === s.id ? { background: "#C33", color: "#fff", border: "1px solid #C33" } : {}) }} onClick={() => setPick(pick === s.id ? null : s.id)}>放 {sealName(s.id)}（{list.filter(m => m.seal_id === s.id).length}）</button>)}
        {edit && cur && <>
          <button type="button" style={B} onClick={() => put(sel, { rotate: (cur.rotate + 90) % 360 })}>轉 90°</button>
          <button type="button" style={{ ...B, color: "#C33" }} onClick={() => { onChange(list.filter((_, j) => j !== sel)); setSel(null); }}>刪除這個位置</button>
        </>}
      </div>
      {edit && <div style={{ fontSize: 12, color: "#777", marginBottom: 8 }}>{pick ? "在頁面上點一下放章" : "先選要放哪顆章，再點頁面；放好可以拖曳，或用方向鍵微調 1 mm"}</div>}
      {list.some(m => !(seals.find(x => x.id === m.seal_id)?.width_mm > 0)) && <div style={{ fontSize: 12, color: "#B45309", marginBottom: 8 }}>虛線框＝印章還沒設定尺寸，只代表位置，大小不準。</div>}
      {list.length > 0 && <div style={{ fontSize: 12, color: "#777", marginBottom: 8 }}>用印位置：{[...new Set(list.map(m => m.page))].sort((a, b) => a - b).map(n => <button type="button" key={n} style={{ ...B, padding: "2px 8px", marginRight: 4, fontSize: 12 }} onClick={() => { setPage(n); setSel(null); }}>第 {n} 頁 ×{list.filter(m => m.page === n).length}</button>)}</div>}
      <div ref={box} onPointerDown={place} style={{ position: "relative", width: "100%", maxWidth: 800, border: "1px solid #ddd", background: "#fff", cursor: edit && pick ? "crosshair" : "default", lineHeight: 0 }}>
        <canvas ref={canvas} style={{ width: "100%", height: "auto" }} />
        {size && list.map((m, i) => {
          if (m.page !== page) return null;
          const s = seals.find(x => x.id === m.seal_id), known = s?.width_mm > 0;
          const side = m.rotate % 180 !== 0, w = known ? (side ? s.height_mm : s.width_mm) : 20, h = known ? (side ? s.width_mm : s.height_mm) : 20;
          return (
            <div key={i} role={edit ? "button" : undefined} tabIndex={edit ? 0 : undefined} aria-label={`${sealName(m.seal_id)} 位置`}
              onPointerDown={e => down(e, i)} onPointerMove={move} onPointerUp={() => { drag.current = null; }} onPointerCancel={() => { drag.current = null; }} onKeyDown={e => key(e, i)} onFocus={() => edit && setSel(i)}
              style={{ position: "absolute", left: `${m.x_mm / size.w * 100}%`, top: `${m.y_mm / size.h * 100}%`, width: `${w / size.w * 100}%`, height: `${h / size.h * 100}%`, transform: "translate(-50%,-50%)", boxSizing: "border-box", border: `2px ${known ? "solid" : "dashed"} #C33`, background: sel === i ? "rgba(204,51,51,.25)" : "rgba(204,51,51,.1)", color: "#C33", fontSize: 11, lineHeight: 1.2, display: "flex", alignItems: "center", justifyContent: "center", textAlign: "center", cursor: edit ? "move" : "default", touchAction: edit ? "none" : "auto", overflow: "hidden", userSelect: "none", WebkitUserSelect: "none" }}>
              <span style={{ transform: `rotate(${m.rotate}deg)`, pointerEvents: "none" }}>{sealName(m.seal_id).split(" ").pop()}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}
