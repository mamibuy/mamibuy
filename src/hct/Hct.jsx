import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { api } from "../labor/api.js";
import { S } from "../contracts/Contracts.jsx";

// 新竹物流：資料在 mini 的後端（跟勞報同一台），這頁只負責畫面。
//   hct        寄件登記：單筆（輸入／掃收執聯十碼貨號）、批次（上傳新竹「託運總表」CSV）
//   hct-claim  待認領：帳單對不到登記的託運單，同事自己認領
//   hct-bill   帳單對帳（管理員）：上傳新竹請款明細 xlsx，自動對部門
//   hct-report 運費報告（管理員）：每月各部門金額，可複製成支出申請單文字
const TH = { padding: "10px 8px", fontWeight: 600, whiteSpace: "nowrap", textAlign: "left" }, TD = { padding: "10px 8px", verticalAlign: "middle", borderTop: "1px solid #F0F0F0" };
const money = (n) => Math.round(Number(n) || 0).toLocaleString("en-US");
const Field = ({ label, children, wide }) => <label style={{ display: "block", gridColumn: wide ? "1 / -1" : undefined }}><span style={S.lbl}>{label}</span>{children}</label>;
const DeptPick = ({ depts, value, onChange, label = "部門" }) => (
  <Field label={label}><select style={S.inp} value={value} onChange={e => onChange(e.target.value)}><option value="">請選</option>{depts.map(d => <option key={d}>{d}</option>)}</select></Field>
);
const HOW = { match: ["登記對上", "#15803D"], hehey: ["和和研訂單", "#7C3AED"], claim: ["認領", "#1D4ED8"], none: ["待認領", "#B45309"] };
const How = ({ r }) => { const [t, c] = HOW[r.how] || HOW.none; return <span style={{ color: c, border: `1px solid ${c}`, borderRadius: 20, padding: "1px 8px", fontSize: 12, whiteSpace: "nowrap" }}>{t}</span>; };
const ymd = (d) => (/^\d{8}$/.test(d || "") ? `${d.slice(0, 4)}/${d.slice(4, 6)}/${d.slice(6)}` : d || "");
const lastMonth = () => { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, "0")}`; };
const monthOpts = () => Array.from({ length: 13 }, (_, i) => { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - i); return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, "0")}`; });
const Msg = ({ m }) => (m ? <p style={{ ...S.hint, color: m.startsWith("❌") ? "#B91C1C" : "#15803D", margin: "10px 0 0" }}>{m}</p> : null);

// ── 讀檔：SheetJS 跟發票頁一樣從 CDN 載
const loadXLSX = () => new Promise((res, rej) => {
  if (window.XLSX) return res(window.XLSX);
  const s = Object.assign(document.createElement("script"), { src: "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js" });
  s.onload = () => res(window.XLSX); s.onerror = () => rej(new Error("讀檔工具載入失敗，請確認網路"));
  document.head.append(s);
});
const unq = (v) => String(v ?? "").replace(/^="?|"$/g, "").trim();
// 回傳二維陣列；新竹的 CSV 是 Big5，讀不出中文標題就改用 UTF-8
async function readSheet(file) {
  const X = await loadXLSX(), buf = await file.arrayBuffer();
  let wb;
  if (/\.csv$/i.test(file.name)) {
    let text = new TextDecoder("big5").decode(buf);
    if (!/貨號|託運|明細表號|收件人/.test(text)) text = new TextDecoder("utf-8").decode(buf);
    wb = X.read(text, { type: "string", raw: true });
  } else wb = X.read(new Uint8Array(buf), { type: "array" });
  return X.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: false }).map(r => r.map(unq));
}
// 找標題列，回傳 [{欄名: 值}]
function table(rows, mustHave) {
  const h = rows.findIndex(r => r.some(c => mustHave.test(c)));
  if (h < 0) return null;
  const head = rows[h];
  return rows.slice(h + 1).filter(r => r.some(Boolean)).map(r => Object.fromEntries(head.map((k, i) => [k, r[i] ?? ""])));
}
const col = (o, names) => { for (const n of names) { const k = Object.keys(o).find(k => k.replace(/\s/g, "") === n); if (k && o[k] !== "") return o[k]; } return ""; };

export default function Hct({ supa, page }) {
  const [boot, setBoot] = useState(null), [err, setErr] = useState("");
  const load = useCallback(async () => { try { setBoot(await api.get(supa, "/hct/boot")); setErr(""); } catch (e) { setErr(e.message); } }, [supa]);
  useEffect(() => { load(); }, [load]);
  if (err) return <div style={S.card}><h3 style={S.h3}>新竹物流暫時連不上</h3><p style={S.hint}>{err}</p><button style={S.btn2} onClick={load}>重試</button></div>;
  if (!boot) return <div style={S.card}><p style={S.hint}>載入中⋯</p></div>;
  const ctx = { supa, boot, reload: load };
  if (page === "hct-claim") return <Claim {...ctx} />;
  if (page === "hct-bill") return boot.isAdmin ? <><Bill {...ctx} /><Depts {...ctx} /></> : <Only />;
  if (page === "hct-report") return boot.isAdmin ? <Report {...ctx} /> : <Only />;
  return <><Register {...ctx} /><Mine {...ctx} /></>;
}
const Only = () => <div style={S.card}><p style={S.hint}>只有管理員可以看這頁。</p></div>;

// ── 寄件登記
const LAST = "hct.last";
function Register({ supa, boot }) {
  const saved = useMemo(() => { try { return JSON.parse(localStorage.getItem(LAST)) || {}; } catch { return {}; } }, []);
  const [mode, setMode] = useState("single");
  const [f, setF] = useState({ dept: saved.dept || "", project: saved.project || "", order_no: saved.order_no || "", note: "" });
  const [no, setNo] = useState(""), [receiver, setReceiver] = useState("");
  const [batch, setBatch] = useState(null), [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const [scan, setScan] = useState(false);
  const set = (k) => (v) => setF(o => ({ ...o, [k]: v }));
  const track = (v) => { const s = unq(v); if (/^\d{10}$/.test(s)) return s; const m = s.match(/(?:^|\D)(\d{10})(?:\D|$)/); return m ? m[1] : ""; };

  const pickFile = async (file) => {
    if (!file) return;
    setMsg(""); setBatch(null);
    try {
      const rows = table(await readSheet(file), /十碼貨號|託運單號/);
      if (!rows) throw new Error("找不到「十碼貨號」欄，請上傳新竹網站「網路託運 > 報表 > 託運總表」下載的 CSV");
      const items = rows.map(r => ({
        tracking_no: col(r, ["十碼貨號", "託運單號", "貨號"]), ref_no: col(r, ["訂單號碼", "客戶單號", "客戶用傳票管理號碼"]),
        receiver: col(r, ["收件人", "收貨人", "收件人姓名"]), dest: col(r, ["到著站", "配送站"]), pieces: col(r, ["件數", "總件數"]),
        ship_date: col(r, ["出貨日期", "發送日", "出貨日", "託運日期"]),
      })).filter(i => track(i.tracking_no));
      if (!items.length) throw new Error("檔案裡沒有十碼貨號");
      setBatch({ name: file.name, items });
    } catch (e) { setMsg("❌ " + e.message); }
  };
  const submit = async () => {
    if (!f.dept) return setMsg("❌ 請選部門");
    const items = mode === "single" ? [{ tracking_no: no, receiver }] : batch?.items || [];
    if (mode === "single" && !track(no)) return setMsg("❌ 十碼貨號要 10 位數字（收執聯上的託運單號）");
    if (!items.length) return setMsg("❌ 請先選託運總表檔案");
    setBusy(true); setMsg("");
    try {
      const r = await api.send(supa, "/hct/shipments", { ...f, items, source: mode === "single" ? "single" : "batch" });
      localStorage.setItem(LAST, JSON.stringify({ dept: f.dept, project: f.project, order_no: f.order_no }));
      const parts = [`✅ 登記 ${r.added} 筆`];
      if (r.dup.length) parts.push(`${r.dup.length} 筆之前已登記（${r.dup.slice(0, 3).map(d => `${d.tracking_no} ${d.dept}${d.created_by_name ? "／" + d.created_by_name : ""}`).join("、")}${r.dup.length > 3 ? "⋯" : ""}）`);
      if (r.bad.length) parts.push(`${r.bad.length} 筆貨號格式不對`);
      setMsg(parts.join("，"));
      setNo(""); setReceiver(""); setBatch(null); setF(o => ({ ...o, note: "" }));
      window.dispatchEvent(new Event("hct-changed"));
    } catch (e) { setMsg("❌ " + e.message); }
    setBusy(false);
  };
  const tab = (id, t) => <button onClick={() => { setMode(id); setMsg(""); }} style={{ ...(mode === id ? S.btn : S.btn2), borderRadius: 20 }}>{t}</button>;
  return (
    <div style={S.card}>
      <h2 style={S.h2}>新竹物流寄件登記</h2>
      <p style={S.hint}>寄完登記在這裡，帳單回來會用十碼貨號自動算到你的部門。紙本「寄件登記表」不用再填。</p>
      <div style={{ ...S.row, margin: "12px 0 16px" }}>{tab("single", "📱 單筆（收執聯）")}{tab("batch", "📄 批次（託運總表 CSV）")}</div>
      {mode === "single" ? (
        <div style={S.grid}>
          <Field label="十碼貨號（收執聯上的託運單號，或貼上 QR 網址）">
            <div style={{ display: "flex", gap: 6 }}>
              <input style={S.inp} inputMode="numeric" value={no} onChange={e => setNo(e.target.value)} placeholder="例：3849301875" />
              {"BarcodeDetector" in window && <button type="button" style={S.btn2} onClick={() => setScan(true)}>掃描</button>}
            </div>
            {no && track(no) && track(no) !== no.trim() && <span style={{ ...S.hint, fontSize: 12 }}>讀到：{track(no)}</span>}
          </Field>
          <Field label="收件人（選填）"><input style={S.inp} value={receiver} onChange={e => setReceiver(e.target.value)} /></Field>
        </div>
      ) : (
        <div style={{ marginBottom: 12 }}>
          <p style={S.hint}>照舊在新竹網站建單，寄出當天到「網路託運 &gt; 報表 &gt; 託運總表」選出貨日，按「CSV下載」，把檔案丟到這裡。</p>
          <input type="file" accept=".csv,.xlsx,.xls" onChange={e => { pickFile(e.target.files[0]); e.target.value = ""; }} />
          {batch && <BatchPreview batch={batch} />}
        </div>
      )}
      <div style={S.grid}>
        <DeptPick depts={boot.depts} value={f.dept} onChange={set("dept")} />
        <Field label="專案名稱（選填，費用報告會分開列）"><input style={S.inp} value={f.project} onChange={e => set("project")(e.target.value)} /></Field>
        <Field label="委刊單號（選填）"><input style={S.inp} value={f.order_no} onChange={e => set("order_no")(e.target.value)} placeholder="例：MK2612007" /></Field>
        <Field label="備註（選填）"><input style={S.inp} value={f.note} onChange={e => set("note")(e.target.value)} /></Field>
      </div>
      <button style={S.btn} disabled={busy} onClick={submit}>{busy ? "登記中⋯" : mode === "single" ? "登記" : `登記 ${batch?.items.length || 0} 筆`}</button>
      <Msg m={msg} />
      {scan && <Scanner onClose={() => setScan(false)} onRead={(v) => { setNo(track(v) || v); setScan(false); }} />}
    </div>
  );
}
function BatchPreview({ batch }) {
  return (
    <div style={{ marginTop: 10, overflowX: "auto" }}>
      <p style={{ ...S.hint, margin: "0 0 6px" }}>{batch.name}：{batch.items.length} 筆</p>
      <table style={{ borderCollapse: "collapse", fontSize: 13, minWidth: 420 }}>
        <thead><tr style={{ background: "#FAFAFA" }}><th style={TH}>十碼貨號</th><th style={TH}>訂單號碼</th><th style={TH}>收件人</th><th style={TH}>件數</th></tr></thead>
        <tbody>{batch.items.slice(0, 5).map((i, k) => <tr key={k}><td style={TD}>{i.tracking_no}</td><td style={TD}>{i.ref_no}</td><td style={TD}>{i.receiver}</td><td style={TD}>{i.pieces}</td></tr>)}</tbody>
      </table>
      {batch.items.length > 5 && <p style={{ ...S.hint, fontSize: 12 }}>⋯還有 {batch.items.length - 5} 筆</p>}
    </div>
  );
}
// 手機相機掃收執聯的 QR／條碼（瀏覽器有 BarcodeDetector 才會出現按鈕；iPhone 可直接用相機掃 QR 再貼上網址）
function Scanner({ onRead, onClose }) {
  const ref = useRef(null), [err, setErr] = useState("");
  useEffect(() => {
    let stream, stop = false;
    (async () => {
      try {
        stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } });
        ref.current.srcObject = stream; await ref.current.play();
        const det = new window.BarcodeDetector();
        while (!stop) {
          const codes = await det.detect(ref.current).catch(() => []);
          if (codes[0]?.rawValue) { onRead(codes[0].rawValue); break; }
          await new Promise(r => setTimeout(r, 250));
        }
      } catch (e) { setErr("開不了相機：" + e.message); }
    })();
    return () => { stop = true; stream?.getTracks().forEach(t => t.stop()); };
  }, [onRead]);
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.85)", zIndex: 400, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 12 }}>
      <video ref={ref} playsInline muted style={{ width: "min(92vw,480px)", borderRadius: 12 }} />
      {err && <p style={{ color: "#fff" }}>{err}</p>}
      <button style={S.btn2} onClick={onClose}>取消</button>
    </div>
  );
}

// ── 我的登記（管理員可看全部）
function Mine({ supa, boot }) {
  const [rows, setRows] = useState(null), [all, setAll] = useState(false), [q, setQ] = useState(""), [msg, setMsg] = useState(""), [edit, setEdit] = useState(null);
  const load = useCallback(async () => { try { setRows(await api.get(supa, `/hct/shipments${all ? "?all=1" : ""}`)); } catch (e) { setMsg("❌ " + e.message); } }, [supa, all]);
  useEffect(() => { load(); const h = () => load(); window.addEventListener("hct-changed", h); return () => window.removeEventListener("hct-changed", h); }, [load]);
  const shown = (rows || []).filter(r => !q || [r.tracking_no, r.receiver, r.dept, r.project, r.order_no, r.ref_no, r.created_by_name].join(" ").includes(q.trim()));
  const del = async (r) => { if (!confirm(`刪除 ${r.tracking_no} 的登記？`)) return; try { await api.send(supa, `/hct/shipments/${r.id}`, {}, "DELETE"); load(); } catch (e) { setMsg("❌ " + e.message); } };
  const saveEdit = async () => { try { await api.send(supa, `/hct/shipments/${edit.id}`, edit, "PUT"); setEdit(null); load(); } catch (e) { setMsg("❌ " + e.message); } };
  return (
    <div style={S.card}>
      <div style={{ ...S.row, justifyContent: "space-between", marginBottom: 10 }}>
        <h3 style={{ ...S.h3, margin: 0 }}>{all ? "全部登記" : "我登記的"}{rows ? `（${shown.length}）` : ""}</h3>
        <div style={S.row}>
          <input style={{ ...S.inp, width: 200 }} value={q} onChange={e => setQ(e.target.value)} placeholder="搜尋貨號、收件人、專案" />
          {boot.isAdmin && <label style={{ ...S.row, gap: 4, fontSize: 13 }}><input type="checkbox" checked={all} onChange={e => setAll(e.target.checked)} />看全部</label>}
        </div>
      </div>
      <Msg m={msg} />
      {!rows ? <p style={S.hint}>載入中⋯</p> : !shown.length ? <p style={S.hint}>還沒有登記。</p> : (
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead><tr style={{ background: "#FAFAFA" }}><th style={TH}>十碼貨號</th><th style={TH}>部門</th><th style={TH}>專案／委刊單號</th><th style={TH}>收件人</th><th style={TH}>出貨日</th>{all && <th style={TH}>登記人</th>}<th style={TH}>登記時間</th><th style={TH}></th></tr></thead>
            <tbody>{shown.slice(0, 300).map(r => edit?.id === r.id ? (
              <tr key={r.id}><td style={TD}>{r.tracking_no}</td>
                <td style={TD}><select style={S.inp} value={edit.dept} onChange={e => setEdit({ ...edit, dept: e.target.value })}>{boot.depts.map(d => <option key={d}>{d}</option>)}</select></td>
                <td style={TD}><input style={S.inp} value={edit.project} onChange={e => setEdit({ ...edit, project: e.target.value })} placeholder="專案" /><input style={{ ...S.inp, marginTop: 4 }} value={edit.order_no} onChange={e => setEdit({ ...edit, order_no: e.target.value })} placeholder="委刊單號" /></td>
                <td style={TD} colSpan={all ? 4 : 3}><div style={S.row}><button style={S.btn} onClick={saveEdit}>儲存</button><button style={S.btn2} onClick={() => setEdit(null)}>取消</button></div></td></tr>
            ) : (
              <tr key={r.id}>
                <td style={{ ...TD, fontVariantNumeric: "tabular-nums" }}>{r.tracking_no}</td><td style={TD}>{r.dept}</td>
                <td style={TD}>{[r.project, r.order_no].filter(Boolean).join("－")}</td><td style={TD}>{r.receiver}</td><td style={TD}>{ymd(r.ship_date)}</td>
                {all && <td style={TD}>{r.created_by_name}</td>}<td style={{ ...TD, color: "#888", whiteSpace: "nowrap" }}>{r.created_at.slice(0, 16)}</td>
                <td style={{ ...TD, whiteSpace: "nowrap" }}><button style={{ ...S.btn2, padding: "4px 10px", fontSize: 12 }} onClick={() => setEdit({ id: r.id, dept: r.dept, project: r.project, order_no: r.order_no, note: r.note })}>改</button> <button style={{ ...S.btn2, padding: "4px 10px", fontSize: 12, color: "#B91C1C" }} onClick={() => del(r)}>刪</button></td>
              </tr>
            ))}</tbody>
          </table>
          {shown.length > 300 && <p style={S.hint}>只顯示最近 300 筆，用搜尋找更早的。</p>}
        </div>
      )}
    </div>
  );
}

// ── 帳單列表（待認領／管理員對帳共用）
function BillTable({ rows, pick, setPick, showHow = true }) {
  const all = rows.length > 0 && rows.every(r => pick.includes(r.id));
  return (
    <div style={{ overflowX: "auto" }}>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
        <thead><tr style={{ background: "#FAFAFA" }}>
          <th style={TH}><input type="checkbox" checked={all} onChange={e => setPick(e.target.checked ? rows.map(r => r.id) : [])} /></th>
          <th style={TH}>發送日</th><th style={TH}>明細表號</th><th style={TH}>管理號碼</th><th style={TH}>出貨人</th><th style={TH}>收貨人</th><th style={TH}>到著站</th><th style={{ ...TH, textAlign: "right" }}>金額</th>
          {showHow && <><th style={TH}>部門</th><th style={TH}>專案</th><th style={TH}>依據</th></>}
        </tr></thead>
        <tbody>{rows.map(r => (
          <tr key={r.id} style={{ background: pick.includes(r.id) ? "#F5F8FF" : undefined }}>
            <td style={TD}><input type="checkbox" checked={pick.includes(r.id)} onChange={e => setPick(p => e.target.checked ? [...p, r.id] : p.filter(x => x !== r.id))} /></td>
            <td style={TD}>{ymd(r.send_date)}</td><td style={{ ...TD, fontVariantNumeric: "tabular-nums" }}>{r.bid}</td><td style={TD}>{r.mgmt}</td>
            <td style={TD}>{r.shipper}</td><td style={TD}>{r.receiver}</td><td style={TD}>{r.dest}</td><td style={{ ...TD, textAlign: "right", fontVariantNumeric: "tabular-nums" }}>{money(r.amount)}</td>
            {showHow && <><td style={TD}>{r.dept || "—"}</td><td style={TD}>{[r.project, r.order_no].filter(Boolean).join("－")}</td><td style={TD}><How r={r} />{r.by ? <span style={{ color: "#888", fontSize: 12 }}> {r.by}</span> : null}</td></>}
          </tr>
        ))}</tbody>
      </table>
    </div>
  );
}
function AssignBar({ boot, count, onAssign, onClear, label = "認領" }) {
  const [f, setF] = useState({ dept: "", project: "", order_no: "" });
  if (!count) return null;
  return (
    <div style={{ ...S.row, background: "#F8F9FC", borderRadius: 10, padding: 10, margin: "10px 0" }}>
      <span style={{ fontSize: 13, fontWeight: 600 }}>已勾 {count} 筆</span>
      <select style={{ ...S.inp, width: 140 }} value={f.dept} onChange={e => setF({ ...f, dept: e.target.value })}><option value="">選部門</option>{boot.depts.map(d => <option key={d}>{d}</option>)}</select>
      <input style={{ ...S.inp, width: 160 }} value={f.project} onChange={e => setF({ ...f, project: e.target.value })} placeholder="專案（選填）" />
      <input style={{ ...S.inp, width: 130 }} value={f.order_no} onChange={e => setF({ ...f, order_no: e.target.value })} placeholder="委刊單號（選填）" />
      <button style={S.btn} disabled={!f.dept} onClick={() => onAssign(f)}>{label}</button>
      {onClear && <button style={S.btn2} onClick={onClear}>取消認領</button>}
    </div>
  );
}

// ── 待認領
function Claim({ supa, boot }) {
  const [month, setMonth] = useState(""), [rows, setRows] = useState(null), [pick, setPick] = useState([]), [msg, setMsg] = useState("");
  const load = useCallback(async () => { try { setRows(await api.get(supa, `/hct/bill-rows${month ? `?month=${month}` : ""}`)); } catch (e) { setMsg("❌ " + e.message); } }, [supa, month]);
  useEffect(() => { load(); setPick([]); }, [load]);
  const open = (rows || []).filter(r => !r.dept), mine = (rows || []).filter(r => r.dept);
  const claim = async (f) => { try { const r = await api.send(supa, "/hct/claim", { ids: pick, ...f }); setMsg(`✅ 認領 ${r.updated} 筆到 ${f.dept}`); setPick([]); load(); } catch (e) { setMsg("❌ " + e.message); } };
  return (
    <div style={S.card}>
      <div style={{ ...S.row, justifyContent: "space-between" }}>
        <h2 style={{ ...S.h2, margin: 0 }}>待認領託運單</h2>
        <select style={{ ...S.inp, width: 140 }} value={month} onChange={e => setMonth(e.target.value)}><option value="">全部月份</option>{boot.months.map(m => <option key={m.month}>{m.month}</option>)}</select>
      </div>
      <p style={S.hint}>新竹帳單上有、但沒人登記的託運單。是你寄的就勾起來選部門認領；剩下的由管理部指定。</p>
      <Msg m={msg} />
      {!rows ? <p style={S.hint}>載入中⋯</p> : !open.length ? <p style={S.hint}>目前沒有待認領的託運單 🎉</p> : (
        <><AssignBar boot={boot} count={pick.length} onAssign={claim} /><BillTable rows={open} pick={pick} setPick={setPick} showHow={false} /></>
      )}
      {mine.length > 0 && !boot.isAdmin && <><h3 style={{ ...S.h3, marginTop: 20 }}>我認領的</h3><BillTable rows={mine} pick={pick} setPick={setPick} /></>}
    </div>
  );
}

// ── 帳單對帳（管理員）
function Bill({ supa, boot, reload }) {
  const [month, setMonth] = useState(boot.months[0]?.month || lastMonth()), [rows, setRows] = useState(null), [pick, setPick] = useState([]);
  const [filter, setFilter] = useState(""), [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const load = useCallback(async () => { try { setRows(await api.get(supa, `/hct/bill-rows?month=${month}`)); } catch (e) { setMsg("❌ " + e.message); } }, [supa, month]);
  useEffect(() => { load(); setPick([]); }, [load]);
  const upload = async (file) => {
    if (!file) return;
    setBusy(true); setMsg("");
    try {
      const t = table(await readSheet(file), /^明細表號$/);
      if (!t) throw new Error("找不到「明細表號」欄，請上傳新竹的請款明細 Excel");
      const body = t.map(r => ({
        bid: col(r, ["明細表號"]), mgmt: col(r, ["客戶用傳票_管理號碼"]), amount: col(r, ["請款金額"]), pieces: col(r, ["總件數"]),
        receiver: col(r, ["收貨人"]), shipper: col(r, ["出貨人"]), dest: col(r, ["到著站"]), send_date: col(r, ["發送日"]),
        sub_code: col(r, ["請款客代_次代號"]), pay_type: col(r, ["明細表種類"]),
      })).filter(r => r.bid);
      const r = await api.send(supa, "/hct/bills", { month, file: file.name, rows: body });
      setMsg(`✅ ${r.month} 匯入 ${r.rows} 筆，共 $${money(r.total)}；${r.unclaimed ? `${r.unclaimed} 筆對不到，已列進待認領` : "全部都對到部門了"}`);
      reload(); load();
    } catch (e) { setMsg("❌ " + e.message); }
    setBusy(false);
  };
  const assign = async (f) => { try { await api.send(supa, "/hct/claim", { ids: pick, ...f }); setPick([]); load(); } catch (e) { setMsg("❌ " + e.message); } };
  const clear = async () => { try { await api.send(supa, "/hct/claim", { ids: pick, clear: true }); setPick([]); load(); } catch (e) { setMsg("❌ " + e.message); } };
  const delMonth = async () => {
    if (!confirm(`刪除 ${month} 已匯入的帳單？（登記資料不會動，手動認領會一起清掉）`)) return;
    try { const [y, m] = month.split("/"); await api.send(supa, `/hct/bills/${y}/${m}`, {}, "DELETE"); reload(); load(); } catch (e) { setMsg("❌ " + e.message); }
  };
  const shown = (rows || []).filter(r => !filter || (filter === "none" ? !r.dept : r.dept === filter));
  const sum = (rs) => rs.reduce((s, r) => s + r.amount, 0);
  const deps = [...new Set((rows || []).map(r => r.dept).filter(Boolean))];
  return (
    <div style={S.card}>
      <h2 style={S.h2}>新竹帳單對帳</h2>
      <div style={{ ...S.row, marginBottom: 8 }}>
        <Field label="對帳月份"><select style={{ ...S.inp, width: 130 }} value={month} onChange={e => setMonth(e.target.value)}>{[...new Set([...boot.months.map(m => m.month), ...monthOpts()])].sort().reverse().map(m => <option key={m}>{m}</option>)}</select></Field>
        <Field label="上傳請款明細（xlsx，可一次選多份）"><input type="file" accept=".xlsx,.xls,.csv" multiple disabled={busy} onChange={async e => { for (const f of e.target.files) await upload(f); e.target.value = ""; }} /></Field>
      </div>
      <p style={S.hint}>新竹每個客代（小件、大件、總公司）各一份帳單，都傳進同一個月份。同一份重傳只會更新金額，已認領的不會被洗掉。</p>
      <Msg m={msg} />
      {rows && rows.length > 0 && (
        <>
          <div style={{ ...S.row, margin: "14px 0 6px" }}>
            <button style={!filter ? S.btn : S.btn2} onClick={() => setFilter("")}>全部 {rows.length}・${money(sum(rows))}</button>
            {rows.some(r => !r.dept) && <button style={filter === "none" ? S.btn : { ...S.btn2, color: "#B45309" }} onClick={() => setFilter("none")}>待認領 {rows.filter(r => !r.dept).length}</button>}
            {deps.map(d => <button key={d} style={filter === d ? S.btn : S.btn2} onClick={() => setFilter(d)}>{d} {rows.filter(r => r.dept === d).length}</button>)}
            <button style={{ ...S.btn2, marginLeft: "auto", color: "#B91C1C" }} onClick={delMonth}>刪除這個月的帳單</button>
          </div>
          <AssignBar boot={boot} count={pick.length} onAssign={assign} onClear={clear} label="指定部門" />
          <BillTable rows={shown} pick={pick} setPick={setPick} />
        </>
      )}
      {rows && !rows.length && <p style={S.hint}>{month} 還沒有匯入帳單。</p>}
    </div>
  );
}
function Depts({ supa, boot, reload }) {
  const [text, setText] = useState(boot.depts.join("\n")), [msg, setMsg] = useState("");
  const saveIt = async () => { try { await api.send(supa, "/hct/depts", { depts: text.split(/\n/).map(s => s.trim()).filter(Boolean) }, "PUT"); setMsg("✅ 已儲存"); reload(); } catch (e) { setMsg("❌ " + e.message); } };
  return (
    <div style={S.card}>
      <h3 style={S.h3}>運費部門清單</h3>
      <p style={S.hint}>一行一個。名字有「和和研」的那個部門，會自動收下管理號碼是和和研訂單號的託運單。</p>
      <textarea style={{ ...S.inp, minHeight: 160, fontFamily: "inherit" }} value={text} onChange={e => setText(e.target.value)} />
      <div style={{ marginTop: 8 }}><button style={S.btn} onClick={saveIt}>儲存</button></div>
      <Msg m={msg} />
    </div>
  );
}

// ── 每月運費報告（管理員）
function Report({ supa, boot }) {
  const [month, setMonth] = useState(boot.months[0]?.month || ""), [rep, setRep] = useState(null), [msg, setMsg] = useState("");
  useEffect(() => { if (!month) return; setRep(null); api.get(supa, `/hct/report?month=${month}`).then(setRep, e => setMsg("❌ " + e.message)); }, [supa, month]);
  if (!boot.months.length) return <div style={S.card}><h2 style={S.h2}>新竹運費報告</h2><p style={S.hint}>還沒有匯入任何帳單，先到「帳單對帳」上傳。</p></div>;
  // 支出申請單格式：(部門) 共計：(金額)元；【專案名稱】-委刊單號
  const lines = rep ? rep.depts.map(d => `${d.dept} 共計：${money(d.total)}元` + (d.projects.length ? "；" + d.projects.map(p => `【${p.project || "未填專案"}】${p.order_no ? "-" + p.order_no : ""} ${money(p.total)}元`).join("、") : "")) : [];
  const copy = async () => { await navigator.clipboard.writeText(`${month} 新竹物流運費\n` + lines.join("\n")); setMsg("✅ 已複製，可以貼到支出申請單"); };
  const csv = async () => {
    const rows = await api.get(supa, `/hct/bill-rows?month=${month}`);
    const head = ["發送日", "明細表號", "管理號碼", "出貨人", "收貨人", "到著站", "金額", "部門", "專案", "委刊單號", "依據"];
    const body = rows.map(r => [r.send_date, r.bid, r.mgmt, r.shipper, r.receiver, r.dest, r.amount, r.dept || "待認領", r.project, r.order_no, (HOW[r.how] || HOW.none)[0]]);
    const text = "﻿" + [head, ...body].map(r => r.map(c => `"${String(c ?? "").replace(/"/g, '""')}"`).join(",")).join("\r\n");
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(new Blob([text], { type: "text/csv" })), download: `新竹運費明細_${month.replace("/", "")}.csv` });
    document.body.append(a); a.click(); a.remove();
  };
  return (
    <div style={S.card}>
      <div style={{ ...S.row, justifyContent: "space-between" }}>
        <h2 style={{ ...S.h2, margin: 0 }}>新竹運費報告</h2>
        <select style={{ ...S.inp, width: 130 }} value={month} onChange={e => setMonth(e.target.value)}>{boot.months.map(m => <option key={m.month}>{m.month}</option>)}</select>
      </div>
      <Msg m={msg} />
      {!rep ? <p style={S.hint}>載入中⋯</p> : (
        <>
          <p style={{ ...S.hint, margin: "12px 0" }}>{rep.count} 筆，合計 <b style={{ color: "#1a1a2e" }}>${money(rep.total)}</b>{rep.unclaimed.count ? <span style={{ color: "#B45309" }}>；還有 {rep.unclaimed.count} 筆 ${money(rep.unclaimed.total)} 待認領，指定完再請款</span> : ""}</p>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14 }}>
            <thead><tr style={{ background: "#FAFAFA" }}><th style={TH}>部門／專案</th><th style={{ ...TH, textAlign: "right" }}>件數</th><th style={{ ...TH, textAlign: "right" }}>金額</th></tr></thead>
            <tbody>{rep.depts.map(d => [
              <tr key={d.dept}><td style={{ ...TD, fontWeight: 700 }}>{d.dept}</td><td style={{ ...TD, textAlign: "right" }}>{d.count}</td><td style={{ ...TD, textAlign: "right", fontWeight: 700 }}>{money(d.total)}</td></tr>,
              ...d.projects.map(p => <tr key={d.dept + p.project + p.order_no}><td style={{ ...TD, paddingLeft: 24, color: "#666" }}>【{p.project || "未填專案"}】{p.order_no ? "-" + p.order_no : ""}</td><td style={{ ...TD, textAlign: "right", color: "#666" }}>{p.count}</td><td style={{ ...TD, textAlign: "right", color: "#666" }}>{money(p.total)}</td></tr>),
            ])}</tbody>
          </table>
          <div style={{ ...S.row, marginTop: 14 }}><button style={S.btn} onClick={copy}>複製支出申請單文字</button><button style={S.btn2} onClick={csv}>下載明細 CSV</button></div>
          <pre style={{ background: "#F8F9FC", borderRadius: 10, padding: 12, fontSize: 13, whiteSpace: "pre-wrap", marginTop: 12 }}>{lines.join("\n")}</pre>
        </>
      )}
    </div>
  );
}
