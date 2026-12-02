// 拉霸式選日期：年／月／日三個滾輪，上下滑停在中間那格就是選到的值。value／onChange 用 "YYYY-MM-DD"
import { useEffect, useRef, useState } from "react";

const H = 40, SHOW = 5; // 每格高度、看得到幾格（中間那格是選到的）
const pad = (n) => String(n).padStart(2, "0");
const days = (y, m) => new Date(y, m, 0).getDate();
const CSS = `
.dw{position:relative}.dw-btn{width:100%;min-height:44px;display:flex;align-items:center;justify-content:space-between;gap:8px;padding:10px 12px;border:1px solid #D8D8DE;border-radius:10px;background:#fff;font:inherit;font-size:15px;color:#1a1a2e;cursor:pointer;text-align:left}
.dw-btn.empty{color:#999}.dw-btn:focus-visible{outline:3px solid #86B7FE;outline-offset:1px}
.dw-pop{position:absolute;z-index:300;top:calc(100% + 6px);left:0;width:min(320px,calc(100vw - 32px));background:#fff;border:1px solid #E2E2E8;border-radius:14px;box-shadow:0 12px 32px rgba(0,0,0,.14);padding:12px}
.dw-cols{position:relative;display:grid;grid-template-columns:1.3fr 1fr 1fr;gap:4px;height:${H * SHOW}px}
.dw-cols::before{content:"";position:absolute;left:0;right:0;top:${H * 2}px;height:${H}px;border-radius:8px;background:#FBEAEA;pointer-events:none}
.dw-cols::after{content:"";position:absolute;inset:0;pointer-events:none;background:linear-gradient(#fff,rgba(255,255,255,0) 38%,rgba(255,255,255,0) 62%,#fff)}
.dw-col{position:relative;overflow-y:auto;scroll-snap-type:y mandatory;scrollbar-width:none;overscroll-behavior:contain;outline:none;border-radius:8px}
.dw-col::-webkit-scrollbar{display:none}.dw-col:focus-visible{box-shadow:inset 0 0 0 2px #86B7FE}
.dw-col div{height:${H}px;line-height:${H}px;text-align:center;scroll-snap-align:center;font-size:17px;color:#555;cursor:pointer;user-select:none;font-variant-numeric:tabular-nums}
.dw-col div.on{color:#B03A3A;font-weight:700}
.dw-act{display:flex;justify-content:space-between;gap:8px;margin-top:12px}.dw-act button{min-height:40px;padding:0 16px;border-radius:10px;border:1px solid #D8D8DE;background:#fff;font:inherit;font-size:14px;cursor:pointer}
.dw-act .ok{background:#D05E5E;border-color:#D05E5E;color:#fff;font-weight:600}
@media(max-width:640px){.dw-pop{position:fixed;top:auto;left:12px;right:12px;bottom:calc(12px + env(safe-area-inset-bottom));width:auto;padding:16px}.dw-act button{min-height:44px}}
`;

function Col({ items, index, onPick, label, fmt }) {
  const ref = useRef(null), timer = useRef(null), quiet = useRef(false);
  // 外面改了值（例如月份變短）：捲到那一格，不觸發 onPick
  useEffect(() => {
    const el = ref.current; if (!el) return;
    if (Math.round(el.scrollTop / H) !== index) { quiet.current = true; el.scrollTop = index * H; setTimeout(() => { quiet.current = false; }, 80); }
  }, [index, items.length]);
  const settle = () => {
    clearTimeout(timer.current);
    if (quiet.current) return;
    timer.current = setTimeout(() => { const i = Math.max(0, Math.min(items.length - 1, Math.round(ref.current.scrollTop / H))); if (i !== index) onPick(i); }, 90);
  };
  const go = (i) => { const j = Math.max(0, Math.min(items.length - 1, i)); ref.current.scrollTo({ top: j * H, behavior: "smooth" }); onPick(j); };
  // 滑鼠滾輪一格動一行（觸控板、手機照原本的慣性滑動）
  const now = useRef(); now.current = { index, go };
  useEffect(() => {
    const el = ref.current, wheel = (e) => { if (e.deltaMode === 0 && Math.abs(e.deltaY) < 50) return; e.preventDefault(); now.current.go(now.current.index + Math.sign(e.deltaY)); };
    el.addEventListener("wheel", wheel, { passive: false });
    return () => el.removeEventListener("wheel", wheel);
  }, [items.length]);
  return (
    <div ref={ref} className="dw-col" role="listbox" aria-label={label} tabIndex={0} onScroll={settle}
      onKeyDown={e => { if (e.key === "ArrowDown") { e.preventDefault(); go(index + 1); } else if (e.key === "ArrowUp") { e.preventDefault(); go(index - 1); } }}>
      <div aria-hidden="true" /><div aria-hidden="true" />
      {items.map((x, i) => <div key={x} role="option" aria-selected={i === index} className={i === index ? "on" : ""} onClick={() => go(i)}>{fmt(x)}</div>)}
      <div aria-hidden="true" /><div aria-hidden="true" />
    </div>
  );
}

export default function DateWheel({ value, onChange, label, placeholder = "選擇日期", min }) {
  const [open, setOpen] = useState(false), box = useRef(null);
  const now = new Date(), base = value ? value.split("-").map(Number) : min ? min.split("-").map(Number) : [now.getFullYear(), now.getMonth() + 1, now.getDate()];
  const [d, setD] = useState(base);
  useEffect(() => { if (open) setD(base); }, [open]);
  useEffect(() => {
    if (!open) return;
    const off = (e) => { if (!box.current?.contains(e.target)) setOpen(false); }, esc = (e) => e.key === "Escape" && setOpen(false);
    document.addEventListener("pointerdown", off); document.addEventListener("keydown", esc);
    return () => { document.removeEventListener("pointerdown", off); document.removeEventListener("keydown", esc); };
  }, [open]);
  const y0 = Math.min(now.getFullYear() - 10, d[0]), years = Array.from({ length: Math.max(now.getFullYear() + 20, d[0]) - y0 + 1 }, (_, i) => y0 + i);
  const months = Array.from({ length: 12 }, (_, i) => i + 1), dd = Array.from({ length: days(d[0], d[1]) }, (_, i) => i + 1);
  const set = (y, m, day) => setD([y, m, Math.min(day, days(y, m))]);
  return (
    <div className="dw" ref={box}>
      <style>{CSS}</style>
      <button type="button" className={value ? "dw-btn" : "dw-btn empty"} aria-label={label} aria-expanded={open} onClick={() => setOpen(!open)}>
        <span>{value ? value.replace(/-/g, "/") : placeholder}</span><span aria-hidden="true">📅</span>
      </button>
      {open && <div className="dw-pop" role="dialog" aria-label={label}>
        <div className="dw-cols">
          <Col label="年" items={years} index={years.indexOf(d[0])} fmt={x => `${x} 年`} onPick={i => set(years[i], d[1], d[2])} />
          <Col label="月" items={months} index={d[1] - 1} fmt={x => `${x} 月`} onPick={i => set(d[0], i + 1, d[2])} />
          <Col label="日" items={dd} index={d[2] - 1} fmt={x => `${x} 日`} onPick={i => set(d[0], d[1], i + 1)} />
        </div>
        <div className="dw-act">
          <button type="button" onClick={() => { onChange(""); setOpen(false); }}>清除</button>
          <span style={{ display: "flex", gap: 8 }}>
            <button type="button" onClick={() => { const t = new Date(); setD([t.getFullYear(), t.getMonth() + 1, t.getDate()]); }}>今天</button>
            <button type="button" className="ok" onClick={() => { onChange(`${d[0]}-${pad(d[1])}-${pad(d[2])}`); setOpen(false); }}>確定</button>
          </span>
        </div>
      </div>}
    </div>
  );
}
