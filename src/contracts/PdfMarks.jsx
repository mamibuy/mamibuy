import { useEffect, useRef, useState } from "react";
import { openPdf } from "./files.js";

// 看 PDF＋印章位置。座標存公釐、印章中心、頁面左上角為原點；大小永遠用印章實際尺寸，和螢幕縮放無關。
// 有 onChange＝可以編輯：把等比例的虛線框拖到頁面上（或點一下框再點頁面），放好可以再拖。
const B = { border: "1px solid #ddd", background: "#fff", color: "#444", padding: "6px 12px", borderRadius: 8, cursor: "pointer", fontSize: 13, whiteSpace: "nowrap" };
const MM = 25.4 / 72;
const round = (n) => Math.round(n * 10) / 10;
const keep = (n, half, max) => half * 2 >= max ? round(max / 2) : round(Math.min(Math.max(n, half), max - half)); // 整個框留在頁面內
const red = (id) => id < 0 ? "#15803D" : "#CC3333"; // 對方的框用綠色
const tint = (id, a) => id < 0 ? `rgba(21,128,61,${a})` : `rgba(204,51,51,${a})`;
const UNKNOWN = 20; // 還沒設定尺寸的印章，先用 20 mm 代表位置

// 騎縫章分到第幾條：8 頁一組，最後只剩 1 頁就併進前一組（和 mini 的 stamp.js 同一套）
const G = 8;
const slice = (i, n) => {
  let g = Math.floor(i / G);
  const last = Math.ceil(n / G) - 1, one = n % G === 1 && last > 0;
  if (one && g === last) g--;
  return { k: i - g * G, n: Math.min(n - g * G, G + (one && g === last - 1 ? 1 : 0)) };
};

export default function PdfMarks({ buf, marks, seals, sealName, onChange, onReady, seams, onSeams, onPages }) {
  const [doc, setDoc] = useState(null);
  const [error, setError] = useState("");
  const [page, setPage] = useState(1);
  const [size, setSize] = useState(null); // 這頁幾公釐
  const [pick, setPick] = useState(null); // 要放哪顆章
  const [sel, setSel] = useState(null);   // 選到第幾個框
  const canvas = useRef(null), box = useRef(null), drag = useRef(null), grab = useRef(null), focus = useRef(null);
  const [minH, setMinH] = useState(0);
  const [ppm, setPpm] = useState(0);      // 螢幕上 1 公釐幾個像素，托盤的框才會和頁面一樣大
  const [ghost, setGhost] = useState(null); // 從托盤拖出來的框
  useEffect(() => {
    if (!size || !box.current) return;
    const f = () => setPpm(box.current ? box.current.clientWidth / size.w : 0);
    f();
    const o = new ResizeObserver(f);
    o.observe(box.current);
    return () => o.disconnect();
  }, [size]);

  useEffect(() => {
    let live = true, d;
    setDoc(null); setMinH(0); setError(""); setPage(1); setSize(null); setSel(null);
    openPdf(buf).then(async x => { d = x; if (!live) { x.destroy(); return; }
      setDoc(x); onPages?.(x.numPages);
      // 騎縫章要每一頁都放得下，所以以最矮的那頁為準（直式橫式混排）
      let m = Infinity;
      for (let i = 1; i <= x.numPages && live; i++) m = Math.min(m, (await x.getPage(i)).getViewport({ scale: 1 }).height * MM);
      if (live) setMinH(m); }).catch(() => live && setError("PDF 打不開"));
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
  const dim = (id, rot = 0) => { const s = seals.find(x => x.id === id), k = s?.width_mm > 0, w = k ? +s.width_mm : UNKNOWN, h = k ? +s.height_mm : UNKNOWN; return rot % 180 ? [h, w] : [w, h]; };
  const fit = (m) => { const [w, h] = dim(m.seal_id, m.rotate); return { ...m, x_mm: keep(m.x_mm, w / 2, size.w), y_mm: keep(m.y_mm, h / 2, size.h) }; };
  const add = (id, x, y) => { onChange([...list, fit({ page, seal_id: id, x_mm: x, y_mm: y, rotate: 0 })]); setSel(list.length); setPick(null); focus.current = list.length; }; // 放好就能用方向鍵微調
  const place = (e) => {
    if (!edit || !size) return;
    if (!pick || !seals.some(s => s.id === pick)) { setSel(null); return; }
    add(pick, ...at(e));
  };
  // 從托盤拖：動超過 6 px 才算拖，不然算點選；拖到畫面上下邊緣會自動捲動
  const grabDown = (e, id) => { if (!size || e.button > 0) return; e.preventDefault(); e.currentTarget.focus(); e.currentTarget.setPointerCapture(e.pointerId); grab.current = { id, x: e.clientX, y: e.clientY, on: false }; };
  const grabMove = (e) => {
    const g = grab.current;
    if (!g) return;
    if (!g.on && Math.hypot(e.clientX - g.x, e.clientY - g.y) < 6) return;
    g.on = true; setPick(null); setGhost({ id: g.id, x: e.clientX, y: e.clientY });
    if (e.clientY > window.innerHeight - 50) window.scrollBy(0, 14); else if (e.clientY < 64) window.scrollBy(0, -14);
  };
  const grabUp = (e) => {
    const g = grab.current;
    grab.current = null; setGhost(null);
    if (!g) return;
    if (!g.on) { setPick(pick === g.id ? null : g.id); return; }
    const b = box.current.getBoundingClientRect(), t = e.currentTarget.closest("[data-tray]").getBoundingClientRect();
    const inTray = e.clientX >= t.left && e.clientX <= t.right && e.clientY >= t.top && e.clientY <= t.bottom;
    if (!inTray && e.clientX >= b.left && e.clientX <= b.right && e.clientY >= b.top && e.clientY <= b.bottom) add(g.id, ...at(e));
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
    put(d.i, fit({ ...list[d.i], x_mm: x + d.dx, y_mm: y + d.dy }));
  };
  const key = (e, i) => {
    if (edit && (e.key === "Delete" || e.key === "Backspace")) { e.preventDefault(); onChange(list.filter((_, j) => j !== i)); setSel(null); return; }
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (!edit || !d || !size) return;
    e.preventDefault();
    put(i, fit({ ...list[i], x_mm: list[i].x_mm + d[0], y_mm: list[i].y_mm + d[1] }));
  };
  useEffect(() => { if (focus.current === null) return; box.current?.querySelector(`[data-mark="${focus.current}"]`)?.focus({ preventScroll: true }); focus.current = null; }, [marks]);
  const seamMove = (i, y) => { const h = dim(seams[i].seal_id)[1]; onSeams(seams.map((m, j) => j === i ? { ...m, y_mm: keep(y, h / 2 + 0.1, minH || Math.min(size.h, 210)) } : m)); };
  const tug = useRef(null);
  if (error) return <div style={{ color: "#C33", fontSize: 14 }}>{error}</div>;
  if (!doc) return <div style={{ color: "#888", fontSize: 14 }}>開啟 PDF⋯</div>;
  const cur = sel !== null ? list[sel] : null;
  const bar = (
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginBottom: 8 }}>
        <button type="button" style={B} disabled={page <= 1} onClick={() => { setPage(page - 1); setSel(null); }}>上一頁</button>
        <span style={{ fontSize: 13 }}>{page} / {doc.numPages}</span>
        <button type="button" style={B} disabled={page >= doc.numPages} onClick={() => { setPage(page + 1); setSel(null); }}>下一頁</button>
        {edit && cur && <>
          <button type="button" style={B} onClick={() => put(sel, fit({ ...cur, rotate: (cur.rotate + 90) % 360 }))}>轉 90°</button>
          <button type="button" style={{ ...B, color: "#C33" }} onClick={() => { onChange(list.filter((_, j) => j !== sel)); setSel(null); }}>刪除</button>
        </>}
      </div>
  );
  return (
    <div>
      {!edit && bar}
      {edit && <style>{".content-area:has([data-tray]){overflow:clip!important}"}</style>}
      {edit && <div data-tray style={{ position: "sticky", top: 62, zIndex: 6, scrollMarginTop: 62, maxWidth: 800, background: "#FFF9F9", border: "1px solid #F3D6D6", borderRadius: 10, padding: "8px 12px", marginBottom: 8, lineHeight: 1.35 }}>
        {bar}
        <div style={{ fontSize: 13, color: "#555", marginBottom: 8 }}>{pick ? "在合約上點一下，框就放到那裡" : "把虛線框拖到要蓋章的地方（框就是實際大小）"}</div>
        <div style={{ display: "flex", gap: 14, flexWrap: "wrap", alignItems: "flex-end" }}>
          {seals.map(s => { const [w, h] = dim(s.id), n = list.filter(m => m.seal_id === s.id).length; return (
            <div key={s.id} style={{ textAlign: "center", fontSize: 12, color: "#555" }}>
              <div role="button" tabIndex={0} aria-pressed={pick === s.id} aria-label={`拖曳 ${sealName(s.id)} 到合約上，或按 Enter 放在頁面中間`}
                onPointerDown={e => grabDown(e, s.id)} onPointerMove={grabMove} onPointerUp={grabUp} onPointerCancel={() => { grab.current = null; setGhost(null); }}
                onKeyDown={e => { if (size && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); add(s.id, size.w / 2, size.h / 2); } }}
                style={{ minWidth: 44, minHeight: 44, display: "flex", alignItems: "center", justifyContent: "center", cursor: "grab", touchAction: "none", userSelect: "none", WebkitUserSelect: "none", WebkitTouchCallout: "none" }}>
                <div style={{ width: w * ppm, height: h * ppm, boxSizing: "border-box", border: `2px dashed ${red(s.id)}`, background: pick === s.id ? tint(s.id, .22) : "#fff", color: red(s.id), display: "flex", alignItems: "center", justifyContent: "center", fontSize: Math.min(12, w * ppm / 2.8), whiteSpace: "nowrap", overflow: "hidden" }}>{sealName(s.id).split(" ").pop()}</div>
              </div>
              <div style={{ marginTop: 4 }}>{sealName(s.id)}{s.width_mm > 0 && <><br />{+s.width_mm}×{+s.height_mm} mm</>}</div>
              <div style={{ color: n ? "#15803D" : "#B45309" }}>{n ? `已放 ${n} 個` : "還沒放"}</div>
            </div>); })}
        </div>
      </div>}
      {ghost && <div style={{ position: "fixed", left: ghost.x, top: ghost.y, width: dim(ghost.id)[0] * ppm, height: dim(ghost.id)[1] * ppm, transform: "translate(-50%,-50%)", boxSizing: "border-box", border: `2px dashed ${red(ghost.id)}`, background: tint(ghost.id, .18), pointerEvents: "none", zIndex: 1000 }} />}
      {list.some(m => !(seals.find(x => x.id === m.seal_id)?.width_mm > 0)) && <div style={{ fontSize: 12, color: "#B45309", marginBottom: 8 }}>有印章還沒設定尺寸，框只代表位置，大小不準。</div>}
      {list.length > 0 && <div style={{ fontSize: 12, color: "#777", marginBottom: 8 }}>用印位置：{[...new Set(list.map(m => m.page))].sort((a, b) => a - b).map(n => <button type="button" key={n} style={{ ...B, padding: "2px 8px", marginRight: 4, fontSize: 12 }} onClick={() => { setPage(n); setSel(null); }}>第 {n} 頁 ×{list.filter(m => m.page === n).length}</button>)}</div>}
      {(seams || []).length > 0 && doc.numPages > 1 && <div style={{ fontSize: 12, color: "#2563EB", marginBottom: 8, lineHeight: 1.5 }}>藍色虛線＝騎縫章，每頁都有一段{onSeams ? "，可以上下拖" : ""}。紙本是攤開實蓋，虛線只代表高度和哪些頁要蓋。</div>}
      <div ref={box} onPointerDown={place} style={{ position: "relative", width: "100%", maxWidth: 800, border: "1px solid #ddd", background: "#fff", cursor: edit && pick ? "crosshair" : "default", lineHeight: 0 }}>
        <canvas ref={canvas} style={{ width: "100%", height: "auto" }} />
        {size && doc.numPages > 1 && (seams || []).map((m, i) => {
          const [w, h] = dim(m.seal_id), p = slice(page - 1, doc.numPages), bg = "rgba(37,99,235,.14)";
          return (
            <div key={"seam" + m.seal_id} role={onSeams ? "slider" : undefined} tabIndex={onSeams ? 0 : undefined} aria-label={`${sealName(m.seal_id).split(" ")[0]} 騎縫章高度`} aria-valuenow={onSeams ? m.y_mm : undefined}
              onPointerDown={e => { e.stopPropagation(); if (!onSeams) return; tug.current = m.y_mm - at(e)[1]; e.currentTarget.setPointerCapture(e.pointerId); }}
              onPointerMove={e => { if (tug.current !== null && onSeams) seamMove(i, at(e)[1] + tug.current); }} onPointerUp={() => { tug.current = null; }} onPointerCancel={() => { tug.current = null; }}
              onKeyDown={e => { const d = { ArrowUp: -1, ArrowDown: 1 }[e.key]; if (d && onSeams) { e.preventDefault(); seamMove(i, m.y_mm + d); } }}
              style={{ position: "absolute", right: 0, top: `${(m.y_mm - h / 2) / size.h * 100}%`, width: `max(${w / p.n / size.w * 100}%, ${onSeams ? 22 : 2}px)`, height: `${h / size.h * 100}%`, display: "flex", justifyContent: "flex-end", cursor: onSeams ? "ns-resize" : "default", touchAction: onSeams ? "none" : "auto" }}>
              <div style={{ width: w / p.n * ppm, height: "100%", boxSizing: "border-box", border: "2px dashed #2563EB", borderRight: "none", background: bg }} />
              <span style={{ position: "absolute", right: "100%", top: "50%", transform: "translateY(-50%)", marginRight: 4, fontSize: 11, lineHeight: 1.25, color: "#2563EB", background: "rgba(255,255,255,.85)", whiteSpace: "nowrap", textAlign: "right", pointerEvents: "none", userSelect: "none" }}>{sealName(m.seal_id).split(" ")[0]} 騎縫<br />第 {p.k + 1}／{p.n} 段</span>
            </div>
          );
        })}
        {size && list.map((m, i) => {
          if (m.page !== page) return null;
          const [w, h] = dim(m.seal_id, m.rotate);
          return (
            <div key={i} data-mark={i} role={edit ? "button" : undefined} tabIndex={edit ? 0 : undefined} aria-label={`${sealName(m.seal_id)} 位置`}
              onPointerDown={e => down(e, i)} onPointerMove={move} onPointerUp={() => { drag.current = null; }} onPointerCancel={() => { drag.current = null; }} onKeyDown={e => key(e, i)} onFocus={() => edit && setSel(i)}
              style={{ position: "absolute", left: `${m.x_mm / size.w * 100}%`, top: `${m.y_mm / size.h * 100}%`, width: `${w / size.w * 100}%`, height: `${h / size.h * 100}%`, transform: "translate(-50%,-50%)", boxSizing: "border-box", border: `2px dashed ${red(m.seal_id)}`, background: tint(m.seal_id, sel === i ? .25 : .1), color: red(m.seal_id), fontSize: Math.min(11, w * ppm / 2.8), whiteSpace: "nowrap", lineHeight: 1.2, display: "flex", alignItems: "center", justifyContent: "center", textAlign: "center", cursor: edit ? "move" : "default", touchAction: edit ? "none" : "auto", overflow: "hidden", userSelect: "none", WebkitUserSelect: "none" }}>
              <span style={{ transform: `rotate(${m.rotate}deg)`, pointerEvents: "none" }}>{sealName(m.seal_id).split(" ").pop()}</span>
            </div>
          );
        })}
      </div>
    </div>
  );
}
