import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { api, save } from "./api.js";
import { readPassbook, comparePassbook } from "./passbook.js";
import { S } from "../contracts/Contracts.jsx";

// 勞報：資料與轉 PDF、寄信、套印 Word 都在 mini 上的勞報後端（mamibuy-sign），這頁只負責畫面。
// 公司端只填公司、專案、金額、兩個 Email；勞方用填寫連結自己填個資、身分證、存摺封面、簽名。
const ST_COLOR = { draft: "#777", waiting: "#B45309", signed: "#1D4ED8", paid: "#15803D", void: "#9CA3AF" };
const EDITABLE = ["draft", "waiting"];   // 勞方還沒簽：可以刪；簽好的只能作廢（紀錄保留）
// 列印簽好的 PDF：載進看不見的框直接叫出列印視窗（瀏覽器擋就改開新分頁）
async function printPdf(supa, id) {
  const blob = await api.blob(supa, `/reports/${id}/pdf?inline=1`);
  const url = URL.createObjectURL(new Blob([blob], { type: "application/pdf" }));
  const f = Object.assign(document.createElement("iframe"), { src: url });
  Object.assign(f.style, { position: "fixed", right: 0, bottom: 0, width: 0, height: 0, border: 0 });
  f.onload = () => { try { f.contentWindow.focus(); f.contentWindow.print(); } catch { window.open(url, "_blank"); } };
  document.body.append(f);
  setTimeout(() => { f.remove(); URL.revokeObjectURL(url); }, 10 * 60 * 1000);
}
const ST_BG = { draft: "#F1F1F3", waiting: "#FEF3E2", signed: "#E6EDFD", paid: "#DDF3E4", void: "#F1F1F3" };
const TH = { padding: "12px 10px", fontWeight: 600, whiteSpace: "nowrap" }, TD = { padding: "14px 10px", verticalAlign: "middle" }, NUMC = { fontVariantNumeric: "tabular-nums" };
const money = (n) => (n == null || n === "" ? "" : Number(n).toLocaleString("en-US"));
const Field = ({ label, children, wide }) => <label style={{ display: "block", gridColumn: wide ? "1 / -1" : undefined }}><span style={S.lbl}>{label}</span>{children}</label>;
const mask = (id) => (id ? id.slice(0, 3) + "*****" + id.slice(-2) : "");
const projName = (p) => (p ? [p.code, p.name].filter(Boolean).join(" ") : "");

// 側邊欄：新增勞報（page=labor，直接開表單）、勞報總覽（page=labor-projects，總覽列表）
const startView = (page) => ({ name: page === "labor" ? "form" : "list", report: null });
export default function Labor({ supa, page, nav }) {
  const [boot, setBoot] = useState(null), [err, setErr] = useState("");
  const [view, setView] = useState(() => startView(page));
  const load = useCallback(async () => {
    try { setBoot(await api.get(supa, "/boot")); setErr(""); } catch (e) { setErr(e.message); }
  }, [supa]);
  useEffect(() => { load(); }, [load]);
  useEffect(() => { setView(startView(page)); }, [page]);
  // 回列表一律回「勞報總覽」那頁，側邊欄才會亮對的那一格
  const go = useCallback((v) => (v.name === "list" && page !== "labor-projects" && nav ? nav("labor-projects") : setView(v)), [page, nav]);
  if (err) return <div style={S.card}><h3 style={S.h3}>勞報系統暫時連不上</h3><p style={S.hint}>{err}</p><button style={S.btn2} onClick={load}>重試</button></div>;
  if (!boot) return <div style={S.card}><p style={S.hint}>載入中⋯</p></div>;
  const ctx = { supa, boot, reload: load, go };
  if (page === "labor-settings") return boot.isAdmin ? <><Settings {...ctx} /><Projects {...ctx} /></> : <div style={S.card}><p style={S.hint}>只有管理員可以改勞報設定。</p></div>;
  if (view.name === "form") return <Form {...ctx} report={view.report} />;
  if (view.name === "view") return <Detail {...ctx} id={view.id} />;
  return <List {...ctx} />;
}

// ── 列表：依狀態篩選、搜尋、勾選後批次匯出或改狀態
function List({ supa, boot, go }) {
  const [rows, setRows] = useState(null), [st, setSt] = useState(""), [dep, setDep] = useState(""), [q, setQ] = useState(""), [pick, setPick] = useState([]), [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const [problems, setProblems] = useState(null);
  const load = useCallback(async () => { try { setRows(await api.get(supa, "/reports")); } catch (e) { setMsg("❌ " + e.message); } }, [supa]);
  useEffect(() => { load(); }, [load]);
  const proj = useMemo(() => Object.fromEntries(boot.projects.map(p => [p.id, p])), [boot]);
  if (!rows) return <div style={S.card}><p style={S.hint}>{msg || "載入中⋯"}</p></div>;
  const depOf = (r) => proj[r.project_id]?.department || "";
  // 部門頁籤：只列看得到的部門（管理員／財務＝全部；其他人＝自己的部門，加上自己開過單的部門）
  const deps = [...new Set([...boot.myDepartments, ...rows.map(depOf)].filter(Boolean))].sort((a, b) => (boot.departments.indexOf(a) + 1 || 99) - (boot.departments.indexOf(b) + 1 || 99));
  const inDep = rows.filter(r => !dep || depOf(r) === dep);
  const count = (s) => inDep.filter(r => !s || r.status === s).length;
  const shown = inDep.filter(r => (!st || r.status === st) && (!q.trim() || [r.report_no, r.data.name, r.data.company, projName(proj[r.project_id]), proj[r.project_id]?.department].some(x => String(x || "").includes(q.trim()))));
  const all = shown.length > 0 && shown.every(r => pick.includes(r.id));
  const net = (list) => list.reduce((s, r) => s + (r.amt?.net || 0), 0);
  const batch = async (action, force = false) => {
    if (!pick.length) return setMsg("請先勾選勞報");
    setBusy(true); setMsg("");
    try {
      const r = await api.file(supa, "/batch", { ids: pick, action, force });
      if (r.json?.problems) { setProblems({ action, list: r.json.problems }); return; }
      if (r.blob) { save(r); setProblems(null); return; }
      setMsg(`✅ ${r.json.count} 張改成「${r.json.label}」`); setPick([]); load();
    } catch (e) { setMsg("❌ " + e.message); } finally { setBusy(false); }
  };
  const picked = () => rows.filter(r => pick.includes(r.id));
  const canTouch = (r) => boot.isAdmin || r.data.createdBy?.email === boot.me?.email;
  // 刪除：只限編輯中（勞方還沒簽）的
  const delPicked = async () => {
    const list = picked(), bad = list.filter(r => !EDITABLE.includes(r.status));
    if (bad.length) return setMsg(`❌ ${bad.map(r => r.report_no).join("、")} 已經簽名，不能刪除，請改用「作廢」`);
    if (list.some(r => !canTouch(r))) return setMsg("❌ 只能刪除自己開的勞報");
    if (!confirm(`刪除 ${list.map(r => r.report_no).join("、")}？刪了不能復原（編號不會重用）。`)) return;
    setBusy(true); setMsg("");
    try { for (const r of list) await api.send(supa, `/reports/${r.id}`, {}, "DELETE"); setMsg(`✅ 已刪除 ${list.length} 張`); setPick([]); load(); }
    catch (e) { setMsg("❌ " + e.message); load(); } finally { setBusy(false); }
  };
  // 作廢：已簽名／已匯款的，紀錄保留、狀態改已作廢
  const voidPicked = async () => {
    const list = picked(), bad = list.filter(r => !["signed", "paid"].includes(r.status));
    if (bad.length) return setMsg(`❌ ${bad.map(r => r.report_no).join("、")} ${bad.every(r => r.status === "void") ? "已經作廢了" : "還沒簽名，請直接刪除"}`);
    const reason = prompt(`作廢 ${list.map(r => r.report_no).join("、")}？\n紀錄會保留、看得到但不能再改。請寫作廢原因：`);
    if (!reason?.trim()) return;
    setBusy(true); setMsg("");
    try { for (const r of list) await api.send(supa, `/reports/${r.id}/void`, { reason }); setMsg(`✅ 已作廢 ${list.length} 張`); setPick([]); load(); }
    catch (e) { setMsg("❌ " + e.message); load(); } finally { setBusy(false); }
  };
  // 勾選的勞報各複製一張新案（內容＋勞方附件都帶過去，對方只要簽名）
  const dupPicked = async () => {
    if (!pick.length) return setMsg("請先勾選勞報");
    const nos = rows.filter(r => pick.includes(r.id)).map(r => r.report_no);
    if (!confirm(`複製 ${nos.join("、")} 各開一張新勞報？\n內容和勞方上傳的附件都會帶過去，對方只要重新簽名。`)) return;
    setBusy(true); setMsg("");
    try {
      const made = [];
      for (const id of pick) made.push((await api.send(supa, `/reports/${id}/duplicate`, { count: 1, withPayee: true })).id);
      if (made.length === 1) return go({ name: "view", id: made[0] });
      setMsg(`✅ 已複製 ${made.length} 張，打開每張把填寫連結傳給對方簽名`); setPick([]); load();
    } catch (e) { setMsg("❌ " + e.message); } finally { setBusy(false); }
  };
  return (
    <div>
      <div style={{ ...S.row, justifyContent: "space-between", marginBottom: 12 }}>
        <h2 style={{ ...S.h2, margin: 0 }}>🗂️ 勞報總覽</h2>
        <button style={S.btn} onClick={() => go({ name: "form", report: null })}>＋ 新增勞報</button>
      </div>
      <div style={{ ...S.grid, gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))" }}>
        {[["待匯款（已簽名）", net(inDep.filter(r => r.status === "signed")), "#1D4ED8"], ["已匯款", net(inDep.filter(r => r.status === "paid")), "#15803D"], ["待勞方填寫", count("waiting") + " 張", "#B45309"]].map(([t, v, c]) => (
          <div key={t} style={{ ...S.card, marginBottom: 0, padding: 16 }}><div style={S.hint}>{t}</div><div style={{ fontSize: 20, fontWeight: 700, color: c, fontVariantNumeric: "tabular-nums" }}>{typeof v === "number" ? `NT$ ${money(v)}` : v}</div></div>
        ))}
      </div>
      {deps.length > 0 && <div role="tablist" aria-label="部門" style={{ ...S.row, gap: 0, borderBottom: "1px solid #E5E5EA", margin: "4px 0 14px" }}>
        {[["", boot.seesAll ? "全部部門" : "全部"], ...deps.map(x => [x, x])].map(([v, l]) => (
          <button key={v} role="tab" aria-selected={dep === v} onClick={() => { setDep(v); setPick([]); }} style={{ background: "none", border: "none", borderBottom: `2px solid ${dep === v ? "#1a1a2e" : "transparent"}`, padding: "10px 16px", marginBottom: -1, fontSize: 14, fontWeight: dep === v ? 700 : 400, color: dep === v ? "#1a1a2e" : "#777", cursor: "pointer" }}>
            {l} <span style={{ color: "#aaa", fontSize: 12 }}>{v ? rows.filter(r => depOf(r) === v).length : rows.length}</span></button>
        ))}
      </div>}
      <div style={S.card}>
        <div style={{ ...S.row, marginBottom: 12 }}>
          {[["", "全部"], ...boot.status.map(s => [s.value, s.label])].map(([v, l]) => (
            <button key={v} onClick={() => setSt(v)} style={{ ...S.btn2, padding: "6px 12px", fontSize: 13, ...(st === v ? { background: "#1a1a2e", color: "#fff", borderColor: "#1a1a2e" } : {}) }}>{l} {count(v)}</button>
          ))}
          <input aria-label="搜尋勞報" placeholder="搜尋編號、姓名、專案、部門" style={{ ...S.inp, width: 240, marginLeft: "auto" }} value={q} onChange={e => setQ(e.target.value)} />
        </div>
        {pick.length > 0 && <div style={{ ...S.row, background: "#F7F7FA", borderRadius: 10, padding: 10, marginBottom: 10 }}>
          <span style={{ fontSize: 13, color: "#444" }}>已勾 {pick.length} 張</span>
          {boot.isAdmin && <><button style={S.btn} disabled={busy} onClick={() => batch("remit-xlsx")}>匯款檔 Excel</button><button style={S.btn2} disabled={busy} onClick={() => batch("remit-csv")}>匯款檔 CSV</button></>}
          <button style={S.btn2} disabled={busy} onClick={dupPicked}>複製開新案</button>
          {picked().every(r => EDITABLE.includes(r.status)) && <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} onClick={delPicked}>刪除</button>}
          {picked().every(r => ["signed", "paid"].includes(r.status)) && <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} onClick={voidPicked}>作廢</button>}
          <button style={S.btn2} disabled={busy} onClick={() => batch("pdf-zip")}>簽好的 PDF</button>
          <button style={S.btn2} disabled={busy} onClick={() => batch("docx-zip")}>Word 打包</button>
          {boot.isAdmin && <select aria-label="批次改狀態" style={{ ...S.inp, width: 150 }} value="" onChange={e => e.target.value && confirm(`勾選的 ${pick.length} 張改成「${boot.status.find(s => s.value === e.target.value).label}」？`) && batch(`status-${e.target.value}`)}>
            <option value="">改狀態⋯</option>{boot.status.filter(s => s.value !== "void").map(s => <option key={s.value} value={s.value}>{s.label}</option>)}</select>}
        </div>}
        {problems && <div role="alert" style={{ border: "2px solid #B45309", borderRadius: 10, padding: 12, marginBottom: 10 }}>
          <b style={{ color: "#B45309" }}>匯款前請確認：</b>
          <ul style={{ margin: "6px 0 10px", paddingLeft: 20, fontSize: 14, color: "#444" }}>{problems.list.map(p => <li key={p}>{p}</li>)}</ul>
          <div style={S.row}><button style={S.btn} disabled={busy} onClick={() => batch(problems.action, true)}>確認過了，照樣匯出</button><button style={S.btn2} onClick={() => setProblems(null)}>先不要</button></div>
        </div>}
        {msg && <p role="status" style={{ fontSize: 14, margin: "0 0 10px" }}>{msg}</p>}
        {!shown.length && <p style={S.hint}>沒有勞報。</p>}
        {shown.length > 0 && <div style={{ overflowX: "auto", margin: "0 -4px" }}><table style={{ width: "100%", borderCollapse: "collapse", fontSize: 14, minWidth: 1100 }}>
          <thead><tr style={{ background: "#F7F7FA", color: "#555", fontSize: 13, textAlign: "left" }}>
            <th style={TH}><input type="checkbox" aria-label="全選" checked={all} onChange={e => setPick(e.target.checked ? shown.map(r => r.id) : [])} /></th>
            {["部門", "勞報編號", "公司", "專案", "領款人", "應領金額", "實領金額", "預計付款日", "實際匯款日", "存摺", "狀態"].map(h => <th key={h} style={{ ...TH, textAlign: h.endsWith("金額") ? "right" : "left" }}>{h}</th>)}
          </tr></thead>
          <tbody>{shown.map(r => {
            const p = proj[r.project_id], s = boot.status.find(x => x.value === r.status);
            return (
              <tr key={r.id} style={{ borderTop: "1px solid #EEE", cursor: "pointer", ...(r.status === "void" ? { color: "#9CA3AF", textDecoration: "line-through" } : {}) }} onClick={() => go({ name: "view", id: r.id })}>
                <td style={TD} onClick={e => e.stopPropagation()}><input type="checkbox" aria-label={`勾選 ${r.report_no}`} checked={pick.includes(r.id)} onChange={e => setPick(e.target.checked ? [...pick, r.id] : pick.filter(x => x !== r.id))} /></td>
                <td style={TD}>{p?.department ? <span style={{ background: "#EEF0FB", color: "#3B4A9C", borderRadius: 6, padding: "3px 8px", fontSize: 12, whiteSpace: "nowrap" }}>{p.department}</span> : ""}</td>
                <td style={{ ...TD, ...NUMC, whiteSpace: "nowrap" }}>{r.report_no}</td>
                <td style={{ ...TD, minWidth: 140 }}>{r.data.company}</td>
                <td style={{ ...TD, minWidth: 120 }}>{projName(p)}</td>
                <td style={{ ...TD, whiteSpace: "nowrap" }}>{r.data.name || <span style={{ color: "#aaa" }}>尚未填寫</span>}</td>
                <td style={{ ...TD, ...NUMC, textAlign: "right", fontWeight: 700, color: "#1F7A3A" }}>{r.amt ? `$${money(r.amt.gross)}` : ""}</td>
                <td style={{ ...TD, ...NUMC, textAlign: "right" }}>{r.amt ? `$${money(r.amt.net)}` : ""}</td>
                <td style={{ ...TD, ...NUMC, whiteSpace: "nowrap" }}>{r.data.payDate || <span style={{ color: "#aaa" }}>—</span>}</td>
                <td style={{ ...TD, ...NUMC, whiteSpace: "nowrap" }}>{r.paid_at ? r.paid_at.slice(0, 10) : <span style={{ color: "#aaa" }}>—</span>}</td>
                <td style={{ ...TD, fontSize: 12, color: !r.data.passbookFile ? "#aaa" : r.passbookProblem ? "#C33" : "#15803D", whiteSpace: "nowrap" }}>{!r.data.passbookFile ? "—" : r.passbookProblem ? "✗ 對不上" : "✓"}</td>
                <td style={TD}><span style={{ display: "inline-flex", alignItems: "center", gap: 6, background: ST_BG[r.status], color: ST_COLOR[r.status], borderRadius: 20, padding: "3px 10px", fontSize: 12, fontWeight: 600, whiteSpace: "nowrap" }}><span style={{ width: 6, height: 6, borderRadius: 3, background: ST_COLOR[r.status] }} />{s?.label}</span></td>
              </tr>
            );
          })}</tbody>
        </table></div>}
      </div>
    </div>
  );
}

// ── 新增／修改（公司端欄位）。改金額不碰勞方個資；兩個 Email 各填各的，瀏覽器不自動填
function Form({ supa, boot, go, reload, report }) {
  const d = report?.data || {};
  const curProj = boot.projects.find(p => p.id === report?.project_id);
  const [v, setV] = useState({ company: d.company || boot.companies[0] || "", department: curProj?.department || "", projectName: curProj?.name || "", payDate: d.payDate || "", incomeType: d.incomeType || "9B", gross: d.gross ?? "", unionExempt: !!d.unionExempt, manual: !!d.manual, tax: d.tax ?? "", health: d.health ?? "", note: d.note || "", pmEmail: d.pmEmail || "", deptEmail: d.deptEmail || "" });
  const [deptTouched, setDeptTouched] = useState(!!d.deptEmail), [pmTouched, setPmTouched] = useState(!!d.pmEmail);
  const [amt, setAmt] = useState(null), [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const set = (o) => setV(x => ({ ...x, ...o }));
  // 部門用選的：部門存檔 Email 從設定帶入（自己改過就不動）
  const pickDept = (dep) => set({ department: dep, ...(!deptTouched && boot.deptEmails[dep] ? { deptEmail: boot.deptEmails[dep] } : {}) });
  // 專案名稱直接打字（不給下拉選單）；打到這個部門用過的專案名，負責人 Email 帶上次用的。兩個 Email 互不影響
  const typeProject = (name) => {
    const p = boot.projects.find(x => x.department === v.department && x.name === name.trim()), o = { projectName: name };
    if (p && !pmTouched && boot.pmEmails[p.id]) o.pmEmail = boot.pmEmails[p.id];
    set(o);
  };
  const timer = useRef();
  useEffect(() => {
    clearTimeout(timer.current);
    timer.current = setTimeout(() => api.send(supa, "/calc", { gross: v.gross, incomeType: v.incomeType, unionExempt: v.unionExempt, manual: v.manual, tax: v.tax, health: v.health, nationality: d.nationality || "tw" }).then(setAmt).catch(() => setAmt(null)), 300);
    return () => clearTimeout(timer.current);
  }, [supa, v.gross, v.incomeType, v.unionExempt, v.manual, v.tax, v.health, d.nationality]);
  const submit = async (e) => {
    e.preventDefault(); setBusy(true); setMsg("");
    try {
      const r = report ? await api.send(supa, `/reports/${report.id}`, v, "PUT") : await api.send(supa, "/reports", v);
      await reload();
      go({ name: "view", id: r.id });
    } catch (e2) { setMsg("❌ " + e2.message); } finally { setBusy(false); }
  };
  return (
    <form onSubmit={submit}>
      <div style={{ ...S.row, marginBottom: 12 }}><button type="button" style={S.btn2} onClick={() => go(report ? { name: "view", id: report.id } : { name: "list" })}>← 返回</button><h2 style={{ ...S.h2, margin: 0 }}>{report ? `修改 ${report.report_no}` : "新增勞報"}</h2></div>
      {!report && <p style={{ ...S.hint, marginTop: 0 }}>公司這邊只填下面這些。存檔後會產生填寫連結，傳給勞方用手機填個資、上傳身分證和存摺封面、簽名；送出後系統自動轉成 PDF，寄給勞方、專案負責人和部門存檔信箱。</p>}
      {report && <p style={{ ...S.hint, marginTop: 0 }}>這裡只改公司這邊的資料（金額、專案、Email），勞方填過的個資不會被動到。</p>}
      <div style={S.card}>
        <h3 style={S.h3}>公司與專案</h3>
        <div style={S.grid}>
          <Field label="公司名稱"><select aria-label="公司名稱" style={S.inp} value={v.company} onChange={e => set({ company: e.target.value })} required>
            {[...new Set([...boot.companies, v.company].filter(Boolean))].map(c => <option key={c}>{c}</option>)}</select></Field>
          <Field label="所屬部門"><select aria-label="所屬部門" style={S.inp} value={v.department} onChange={e => pickDept(e.target.value)} required>
            <option value="">請選擇</option>{[...new Set([...boot.departments, v.department].filter(Boolean))].map(x => <option key={x}>{x}</option>)}</select></Field>
          <Field label="專案名稱"><input aria-label="專案名稱" autoComplete="off" style={S.inp} value={v.projectName} onChange={e => typeProject(e.target.value)} required placeholder="例 人資顧問費" /></Field>
        </div>
        <div style={S.grid}>
          <Field label="專案負責人 Email（簽好的 PDF 副本給他）"><input type="email" name="labor-pm" autoComplete="off" style={S.inp} value={v.pmEmail} onChange={e => { setPmTouched(true); set({ pmEmail: e.target.value }); }} required /></Field>
          <Field label="部門存檔 Email（從勞報設定帶入，可以改）"><input type="email" name="labor-archive" autoComplete="off" style={S.inp} value={v.deptEmail} onChange={e => { setDeptTouched(true); set({ deptEmail: e.target.value }); }} required /></Field>
        </div>
      </div>
      <div style={S.card}>
        <h3 style={S.h3}>金額與所得類別</h3>
        <div style={{ ...S.row, marginBottom: 12 }}>{boot.incomeTypes.map(t => <label key={t.value} style={{ ...S.row, gap: 6, fontSize: 14, color: "#444", cursor: "pointer" }}><input type="radio" name="incomeType" checked={v.incomeType === t.value} onChange={() => set({ incomeType: t.value })} />{t.label}</label>)}</div>
        <div style={S.grid}>
          <Field label="預計付款日期"><input type="date" aria-label="預計付款日期" style={S.inp} value={v.payDate} onChange={e => set({ payDate: e.target.value })} required /></Field>
          <Field label="應領款金額 NT$"><input type="number" min="0" inputMode="numeric" style={S.inp} value={v.gross} onChange={e => set({ gross: e.target.value })} required /></Field>
          <Field label="內部備註（不印在勞報上）"><input style={S.inp} value={v.note} onChange={e => set({ note: e.target.value })} /></Field>
        </div>
        <div style={{ ...S.row, marginBottom: 12 }}>
          <label style={{ ...S.row, gap: 6, fontSize: 14, color: "#444" }}><input type="checkbox" checked={v.unionExempt} onChange={e => set({ unionExempt: e.target.checked })} />有職業工會加保證明（免扣補充保費）</label>
          <label style={{ ...S.row, gap: 6, fontSize: 14, color: "#444" }}><input type="checkbox" checked={v.manual} onChange={e => set({ manual: e.target.checked })} />手動調整代扣金額</label>
        </div>
        {v.manual && <div style={S.grid}>
          <Field label="代扣所得稅額"><input type="number" min="0" style={S.inp} value={v.tax} onChange={e => set({ tax: e.target.value })} /></Field>
          <Field label="代扣補充保費"><input type="number" min="0" style={S.inp} value={v.health} onChange={e => set({ health: e.target.value })} /></Field>
        </div>}
        <Amounts amt={amt} />
        {d.nationality && d.nationality !== "tw" ? <p style={S.hint}>試算依勞方填的國籍身分計算。</p> : <p style={S.hint}>試算以本國籍計；勞方若選外國籍，送出時會依規則重算。</p>}
      </div>
      {msg && <p role="alert" style={{ color: "#C33", fontSize: 14 }}>{msg}</p>}
      <div style={S.row}><button style={S.btn} disabled={busy}>{report ? "儲存" : "建立並產生填寫連結"}</button><button type="button" style={S.btn2} onClick={() => go(report ? { name: "view", id: report.id } : { name: "list" })}>取消</button></div>
    </form>
  );
}

const Amounts = ({ amt }) => !amt ? <p style={S.hint}>填金額、所得類別後會自動試算。</p> : (
  <table style={{ fontSize: 14, borderCollapse: "collapse", margin: "4px 0 8px" }}><tbody>
    {[["應領款金額", amt.gross, ""], ["(-) 代扣所得稅", amt.tax, amt.taxNote], ["(-) 代扣補充保費", amt.health, amt.healthNote]].map(([a, b, c]) => <tr key={a}><td style={{ padding: "3px 16px 3px 0", color: "#555" }}>{a}</td><td style={{ padding: "3px 16px 3px 0", textAlign: "right", fontVariantNumeric: "tabular-nums" }}>NT$ {money(b)}</td><td style={{ color: "#999", fontSize: 12 }}>{c}</td></tr>)}
    <tr style={{ borderTop: "1px solid #eee" }}><td style={{ padding: "6px 16px 3px 0", fontWeight: 700 }}>(=) 實領金額</td><td style={{ padding: "6px 16px 3px 0", textAlign: "right", fontWeight: 700, fontVariantNumeric: "tabular-nums" }}>NT$ {money(amt.net)}</td><td /></tr>
  </tbody></table>
);

// 有登入憑證才看得到的圖（身分證、存摺、簽名）：抓回來轉成本機網址
function useBlobUrl(supa, name) {
  const [url, setUrl] = useState(null);
  useEffect(() => {
    if (!name) return setUrl(null);
    let u, dead = false;
    api.blob(supa, `/upload/${name}`).then(b => { if (!dead) { u = URL.createObjectURL(b); setUrl(u); } }).catch(() => setUrl(null));
    return () => { dead = true; if (u) URL.revokeObjectURL(u); };
  }, [supa, name]);
  return url;
}
const Pic = ({ supa, name, label }) => {
  const url = useBlobUrl(supa, name);
  return <figure style={{ margin: 0 }}><figcaption style={S.lbl}>{label}</figcaption>
    {!name ? <div style={{ ...S.hint, border: "1px dashed #ddd", borderRadius: 8, padding: 18, textAlign: "center" }}>還沒上傳</div>
      : url ? <a href={url} target="_blank" rel="noreferrer"><img src={url} alt={label} style={{ width: "100%", maxHeight: 180, objectFit: "contain", background: "#F7F7FA", borderRadius: 8 }} /></a> : <div style={S.hint}>載入中⋯</div>}
  </figure>;
};

// ── 單張勞報
function Detail({ supa, boot, go, id }) {
  const [r, setR] = useState(null), [busy, setBusy] = useState(false), [msg, setMsg] = useState(""), [copied, setCopied] = useState(false), [edit, setEdit] = useState(false);
  const load = useCallback(async () => { try { setR(await api.get(supa, `/reports/${id}`)); } catch (e) { setMsg("❌ " + e.message); } }, [supa, id]);
  useEffect(() => { load(); }, [load]);
  // 背景轉 PDF、寄信中：每 4 秒更新一次
  useEffect(() => { if (r?.job?.state !== "running") return; const t = setTimeout(load, 4000); return () => clearTimeout(t); }, [r, load]);
  if (!r) return <div style={S.card}><p style={S.hint}>{msg || "載入中⋯"}</p><button style={S.btn2} onClick={() => go({ name: "list" })}>回列表</button></div>;
  const d = r.data, p = boot.projects.find(x => x.id === r.project_id), s = boot.status.find(x => x.value === r.status);
  const bank = boot.banks.find(b => b.code === d.bankCode)?.name || "";
  const act = async (fn, ok) => { setBusy(true); setMsg(""); try { const x = await fn(); if (x?.id === r.id) setR(x); if (ok) setMsg("✅ " + ok); } catch (e) { setMsg("❌ " + e.message); } finally { setBusy(false); } };
  const dl = (path) => act(async () => save(await api.file(supa, path)));
  const copy = async () => { await navigator.clipboard.writeText(r.link); setCopied(true); setTimeout(() => setCopied(false), 2000); };
  // 複製開新案：公司、專案、金額、勞方資料、證件、存摺、附件全部帶過去，勞方打開連結只要簽名
  const dup = () => {
    if (!confirm(`複製 ${r.report_no} 開一張新勞報？\n內容和勞方上傳的附件都會帶過去，對方只要重新簽名。`)) return;
    act(async () => { const x = await api.send(supa, `/reports/${r.id}/duplicate`, { count: 1, withPayee: true }); go({ name: "view", id: x.id }); });
  };
  const rows = [["公司", d.company], ["部門", p?.department], ["專案", projName(p)], ["專案負責人 Email", d.pmEmail], ["部門存檔 Email", d.deptEmail], ["預計付款日期", d.payDate], ["所得類別", boot.incomeTypes.find(t => t.value === d.incomeType)?.label], ["內部備註", d.note], ["開單人", d.createdBy?.name]];
  const payee = [["Email", d.email], ["國籍身分", boot.nationalities.find(n => n.value === d.nationality)?.label], ["姓名", d.name], ["身分證(護照)號", mask(d.idNo)], ["出生日期", d.birth], ["手機", d.phone], ["戶籍地址", d.regAddr], ["通訊地址", d.mailSame ? "同戶籍" : d.mailAddr], ["銀行", d.bankCode && `${d.bankCode} ${bank}`], ["分行", d.bankBranch], ["帳號", d.account], ["戶名", d.accountName || (d.name ? `${d.name}（同姓名）` : "")], ["簽名日期", d.signDate]];
  const Dl = ({ list }) => <dl style={{ display: "grid", gridTemplateColumns: "max-content 1fr", gap: "6px 16px", margin: 0, fontSize: 14 }}>{list.map(([a, b]) => b ? [<dt key={a} style={{ color: "#777" }}>{a}</dt>, <dd key={a + "v"} style={{ margin: 0, overflowWrap: "anywhere" }}>{b}</dd>] : null)}</dl>;
  return (
    <div>
      <div style={{ ...S.row, marginBottom: 12 }}>
        <button style={S.btn2} onClick={() => go({ name: "list" })}>← 列表</button>
        <h2 style={{ ...S.h2, margin: 0 }}>{d.name || "尚未填寫"} <span style={{ fontSize: 14, color: "#888", fontWeight: 400 }}>{r.report_no}</span></h2>
        <span style={{ color: ST_COLOR[r.status], border: `1px solid ${ST_COLOR[r.status]}`, borderRadius: 20, padding: "2px 10px", fontSize: 12 }}>{s?.label}</span>
      </div>
      {msg && <p role="status" style={{ fontSize: 14 }}>{msg}</p>}
      {r.status === "void" && <div style={{ ...S.card, border: "2px solid #9CA3AF", background: "#F9FAFB" }}>
        <h3 style={{ ...S.h3, color: "#555" }}>這張勞報已作廢</h3>
        <p style={{ ...S.hint, margin: 0 }}>{d.voided?.at?.slice(0, 16).replace("T", " ")}　{d.voided?.by} 作廢　原因：{d.voided?.reason}{d.voided?.from === "paid" ? `（作廢前已匯款${d.voided.paidAt ? "，" + d.voided.paidAt.slice(0, 10) : ""}）` : ""}</p>
        <p style={{ ...S.hint, margin: "4px 0 0" }}>紀錄和簽好的 PDF 都保留，但不能再修改或重新開放。勞方的填寫連結也已失效。</p>
      </div>}
      {r.status === "waiting" && <div style={{ ...S.card, border: "2px solid #B45309" }}>
        <h3 style={S.h3}>把填寫連結傳給勞方</h3>
        <p style={{ ...S.hint, marginTop: 0 }}>勞方用手機打開，填個資、上傳身分證和存摺封面、簽名。金額和公司勞方改不了。</p>
        <div style={S.row}><input readOnly aria-label="填寫連結" style={{ ...S.inp, flex: "1 1 260px", width: "auto" }} value={r.link} onFocus={e => e.target.select()} /><button style={S.btn} onClick={copy}>{copied ? "已複製" : "複製連結"}</button></div>
      </div>}
      {r.job?.state === "running" && <div style={{ ...S.card, color: "#1D4ED8" }} aria-live="polite">正在產生 PDF 並寄信⋯</div>}
      {r.job?.state === "error" && <div style={{ ...S.card, color: "#C33" }}>產生 PDF 或寄信失敗：{r.job.error}</div>}
      {d.mail && <p style={{ ...S.hint, marginTop: 0 }}>{d.mail.ok ? (d.mail.dryRun ? "寄信沒有開啟（只產生信件，沒有寄出）。" : `已寄出：${[d.email, d.pmEmail, d.deptEmail].filter(Boolean).join("、")}`) : `寄信失敗：${d.mail.error}`}</p>}
      <div style={S.card}>
        <div style={{ ...S.row, justifyContent: "space-between", alignItems: "flex-start" }}>
          <div><h3 style={S.h3}>公司這邊</h3><Dl list={rows} /></div>
          <div><h3 style={S.h3}>金額</h3><Amounts amt={r.amt} /></div>
        </div>
        <div style={{ ...S.row, marginTop: 14 }}>
          {r.status !== "void" && (r.status !== "paid" || boot.isAdmin) && <button style={S.btn} disabled={busy} onClick={() => go({ name: "form", report: r })}>修改金額／專案</button>}
          <button style={S.btn2} disabled={busy} onClick={dup}>複製開新案</button>
          <button style={S.btn2} disabled={busy} onClick={() => dl(`/reports/${r.id}/docx`)}>下載 Word</button>
          {d.pdfFile && <button style={S.btn} disabled={busy} onClick={() => act(() => printPdf(supa, r.id))}>🖨️ 列印簽好的 PDF</button>}
          {d.pdfFile && <button style={S.btn2} disabled={busy} onClick={() => dl(`/reports/${r.id}/pdf`)}>下載簽好的 PDF</button>}
        </div>
      </div>
      <div style={S.card}>
        <div style={{ ...S.row, justifyContent: "space-between" }}><h3 style={{ ...S.h3, margin: 0 }}>勞方資料</h3>{boot.isAdmin && d.name && !edit && <button style={S.btn2} onClick={() => setEdit(true)}>幫勞方修正</button>}</div>
        <div style={{ marginTop: 12 }}>{edit ? <PayeeEdit supa={supa} boot={boot} r={r} onDone={(x) => { setEdit(false); if (x) setR(x); }} /> : d.name ? <Dl list={payee} /> : <p style={S.hint}>勞方還沒填寫。</p>}</div>
        <div style={{ ...S.grid, marginTop: 16 }}>
          <Pic supa={supa} name={d.idFrontFile} label="身分證正面" />
          <Pic supa={supa} name={d.idBackFile} label="身分證反面" />
          <Pic supa={supa} name={d.signatureFile} label="簽名" />
        </div>
      </div>
      <Passbook supa={supa} boot={boot} r={r} onSaved={setR} />
      {(d.attachments || []).length > 0 && <div style={S.card}><h3 style={S.h3}>其他附件</h3><div style={S.row}>{d.attachments.map(a => <button key={a.file} style={S.btn2} onClick={() => act(async () => save({ blob: await api.blob(supa, `/upload/${a.file}`), name: a.name }))}>{a.name}</button>)}</div></div>}
      <div style={S.card}>
        <h3 style={S.h3}>其他動作</h3>
        <div style={S.row}>
          {["signed", "paid"].includes(r.status) && (boot.isAdmin || r.status === "signed") && (boot.isAdmin || r.data.createdBy?.email === boot.me?.email) && <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} onClick={() => { const reason = prompt(`作廢 ${r.report_no}？紀錄會保留但不能再改。請寫作廢原因：`); if (reason?.trim()) act(() => api.send(supa, `/reports/${r.id}/void`, { reason }), "已作廢"); }}>作廢</button>}
          {["signed", "paid"].includes(r.status) && <button style={S.btn2} disabled={busy} onClick={() => confirm("讓勞方用同一個連結修改後再送出一次？") && act(() => api.send(supa, `/reports/${r.id}/reopen`, {}), "已重新開放填寫")}>重新開放勞方填寫</button>}
          {r.status !== "void" && d.signatureFile && d.email && <button style={S.btn2} disabled={busy} onClick={() => act(() => api.send(supa, `/reports/${r.id}/resend`, {}), "重新產生 PDF 並寄出中")}>重新產生 PDF 並寄出</button>}
          {boot.isAdmin && r.status === "signed" && <button style={S.btn} disabled={busy} onClick={() => confirm(r.passbookProblem ? `${r.passbookProblem}，確定已經匯款？` : "確定已經匯款？") && act(() => api.send(supa, `/reports/${r.id}/status`, { status: "paid" }), "已標記為已匯款")}>標記已匯款</button>}
          {boot.isAdmin && r.status === "paid" && <button style={S.btn2} disabled={busy} onClick={() => act(() => api.send(supa, `/reports/${r.id}/status`, { status: "signed" }), "已改回已簽名")}>改回未匯款</button>}
          {EDITABLE.includes(r.status) && (boot.isAdmin || r.data.createdBy?.email === boot.me?.email) && <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} onClick={() => confirm(`刪除 ${r.report_no}？編號不會重用，刪了不能復原。`) && act(async () => { await api.send(supa, `/reports/${r.id}`, {}, "DELETE"); go({ name: "list" }); })}>刪除</button>}
        </div>
      </div>
    </div>
  );
}

const PAYEE_KEYS = [["email", "Email", "email"], ["name", "姓名"], ["idNo", "身分證(護照)號"], ["birth", "出生日期", "date"], ["phone", "手機"], ["regAddr", "戶籍地址"], ["mailAddr", "通訊地址"], ["bankBranch", "分行"], ["account", "帳號"], ["accountName", "戶名（與姓名不同才填）"]];
function PayeeEdit({ supa, boot, r, onDone }) {
  const [v, setV] = useState(() => Object.fromEntries([...PAYEE_KEYS.map(([k]) => [k, r.data[k] ?? ""]), ["bankCode", r.data.bankCode || ""], ["nationality", r.data.nationality || "tw"], ["mailSame", !!r.data.mailSame]]));
  const [busy, setBusy] = useState(false), [msg, setMsg] = useState("");
  const submit = async (e) => { e.preventDefault(); setBusy(true); setMsg(""); try { onDone(await api.send(supa, `/reports/${r.id}/payee`, v, "PUT")); } catch (e2) { setMsg("❌ " + e2.message); } finally { setBusy(false); } };
  return (
    <form onSubmit={submit}>
      <div style={S.grid}>
        <Field label="國籍身分"><select style={S.inp} value={v.nationality} onChange={e => setV({ ...v, nationality: e.target.value })}>{boot.nationalities.map(n => <option key={n.value} value={n.value}>{n.label}</option>)}</select></Field>
        {PAYEE_KEYS.map(([k, l, t]) => <Field key={k} label={l}><input type={t || "text"} autoComplete="off" style={S.inp} value={v[k]} onChange={e => setV({ ...v, [k]: e.target.value })} /></Field>)}
        <Field label="銀行"><select style={S.inp} value={v.bankCode} onChange={e => setV({ ...v, bankCode: e.target.value })}><option value="">請選</option>{boot.banks.map(b => <option key={b.code} value={b.code}>{b.label}</option>)}{v.bankCode && !boot.banks.some(b => b.code === v.bankCode) && <option value={v.bankCode}>{v.bankCode}</option>}</select></Field>
      </div>
      <label style={{ ...S.row, gap: 6, fontSize: 14, color: "#444", marginBottom: 12 }}><input type="checkbox" checked={v.mailSame} onChange={e => setV({ ...v, mailSame: e.target.checked })} />通訊地址同戶籍</label>
      {msg && <p role="alert" style={{ color: "#C33", fontSize: 14 }}>{msg}</p>}
      <div style={S.row}><button style={S.btn} disabled={busy}>儲存</button><button type="button" style={S.btn2} onClick={() => onDone(null)}>取消</button></div>
    </form>
  );
}

// ── 存摺封面：看照片、在這台電腦上重新辨識比對、補傳或換一張
function Passbook({ supa, boot, r, onSaved }) {
  const d = r.data, c = d.passbookCheck, url = useBlobUrl(supa, d.passbookFile);
  const [state, setState] = useState(""), [busy, setBusy] = useState(false);
  const fields = { bankName: boot.banks.find(b => b.code === d.bankCode)?.name, account: d.account, name: d.accountName || d.name };
  const mark = (ok, label) => ok === true ? <span style={{ color: "#15803D" }}>✓ {label}</span> : ok === false ? <span style={{ color: "#C33" }}>✗ {label}對不上</span> : <span style={{ color: "#999" }}>－ {label === "戶名" ? "戶名請自己核對" : `${label}沒讀到`}</span>;
  const check = async (blob) => { const text = await readPassbook(blob, (p) => setState(`正在這台電腦上辨識存摺⋯ ${p}%`)); return { ...comparePassbook(text, fields), text: text.slice(0, 600) }; };
  const recheck = async () => {
    setBusy(true); setState("正在這台電腦上辨識存摺（照片不會送到辨識服務）⋯");
    try { const blob = await api.blob(supa, `/upload/${d.passbookFile}`); onSaved(await api.send(supa, `/reports/${r.id}/passbook-check`, await check(blob))); setState(""); }
    catch (e) { setState("❌ " + e.message); } finally { setBusy(false); }
  };
  const upload = async (file) => {
    if (!file) return;
    setBusy(true); setState("正在這台電腦上辨識存摺（照片不會送到辨識服務）⋯");
    try {
      let result = null; try { result = await check(file); } catch { result = null; }
      const fd = new FormData(); fd.append("passbook", file); if (result) fd.append("passbookCheck", JSON.stringify(result));
      onSaved(await api.form(supa, `/reports/${r.id}/passbook`, fd)); setState(result ? "" : "照片已上傳，但沒辦法自動辨識，請人工核對。");
    } catch (e) { setState("❌ " + e.message); } finally { setBusy(false); }
  };
  return (
    <div style={{ ...S.card, ...(r.passbookProblem && d.passbookFile ? { border: "2px solid #C33" } : {}) }}>
      <h3 style={S.h3}>存摺封面</h3>
      <div style={{ ...S.row, alignItems: "flex-start", gap: 20 }}>
        <div style={{ flex: "0 1 320px" }}>{d.passbookFile ? (url ? <a href={url} target="_blank" rel="noreferrer"><img src={url} alt="存摺封面" style={{ width: "100%", maxHeight: 220, objectFit: "contain", background: "#F7F7FA", borderRadius: 8 }} /></a> : <p style={S.hint}>載入中⋯</p>) : <p style={{ ...S.hint, margin: 0 }}>勞方還沒上傳存摺封面。</p>}</div>
        <div style={{ flex: "1 1 260px" }}>
          {d.passbookFile && <p style={{ fontSize: 14, margin: "0 0 8px" }}>{c ? <>{mark(c.bank, "銀行")}　{mark(c.account, "帳號")}　{mark(c.name, "戶名")}</> : <span style={{ color: "#999" }}>還沒辨識</span>}</p>}
          {d.passbookFile && <p style={{ ...S.hint, margin: "0 0 10px" }}>比對對象：{fields.bankName || "（沒填銀行）"}・{d.account || "（沒填帳號）"}・{fields.name || "（沒填戶名）"}。照片模糊或反光會讀錯，請看照片確認。</p>}
          <div style={S.row}>
            {d.passbookFile && <button style={S.btn2} disabled={busy} onClick={recheck}>重新辨識比對</button>}
            <label style={{ ...S.btn2, display: "inline-block", opacity: busy ? 0.5 : 1 }}>{d.passbookFile ? "換一張" : "上傳存摺封面"}<input type="file" accept="image/jpeg,image/png" hidden disabled={busy} onChange={e => upload(e.target.files[0])} /></label>
          </div>
          {state && <p role="status" style={{ fontSize: 14, margin: "10px 0 0" }}>{state}</p>}
        </div>
      </div>
    </div>
  );
}

// ── 專案（依部門）
function Projects({ supa, boot, reload }) {
  const [data, setData] = useState(null), [f, setF] = useState({ department: boot.departments[0] || "", code: "", name: "", company: "" }), [msg, setMsg] = useState("");
  useEffect(() => { api.get(supa, "/projects").then(setData).catch(e => setMsg("❌ " + e.message)); }, [supa]);
  const saveP = async (p) => { setMsg(""); try { setData(await api.send(supa, "/projects", p)); reload(); return true; } catch (e) { setMsg("❌ " + e.message); return false; } };
  if (!data) return <div style={S.card}><p style={S.hint}>{msg || "載入中⋯"}</p></div>;
  return (
    <div>
      <h2 style={S.h2}>專案管理</h2>
      <p style={{ ...S.hint, marginTop: -6 }}>新增勞報時打的專案名稱會自動建在這裡；不用的專案封存後就不會再出現在提示裡。</p>
      {boot.isAdmin && <form style={S.card} onSubmit={async e => { e.preventDefault(); if (await saveP(f)) setF({ ...f, code: "", name: "" }); }}>
        <h3 style={S.h3}>新增專案</h3>
        <div style={S.grid}>
          <Field label="部門"><select style={S.inp} value={f.department} onChange={e => setF({ ...f, department: e.target.value })}>{boot.departments.map(x => <option key={x}>{x}</option>)}</select></Field>
          <Field label="專案編號（可空白）"><input style={S.inp} value={f.code} onChange={e => setF({ ...f, code: e.target.value })} /></Field>
          <Field label="專案名稱"><input style={S.inp} required value={f.name} onChange={e => setF({ ...f, name: e.target.value })} /></Field>
          <Field label="預設公司"><select style={S.inp} value={f.company} onChange={e => setF({ ...f, company: e.target.value })}><option value="">不指定</option>{boot.companies.map(c => <option key={c}>{c}</option>)}</select></Field>
        </div>
        <button style={S.btn}>新增</button>
      </form>}
      {msg && <p role="alert" style={{ color: "#C33", fontSize: 14 }}>{msg}</p>}
      {boot.departments.map(dep => { const ps = data.projects.filter(p => p.department === dep); return ps.length ? (
        <div key={dep} style={S.card}><h3 style={S.h3}>{dep}</h3>
          {ps.map(p => <div key={p.id} style={{ ...S.row, padding: "8px 0", borderTop: "1px solid #F5F5F5", opacity: p.archived ? 0.5 : 1 }}>
            <span style={{ flex: 1, fontSize: 14 }}>{projName(p)} <span style={{ color: "#999", fontSize: 12 }}>{p.company} ・{data.counts[p.id] || 0} 張</span></span>
            {boot.isAdmin && <button style={{ ...S.btn2, padding: "4px 10px", fontSize: 12 }} onClick={() => saveP({ ...p, archived: !p.archived })}>{p.archived ? "取消封存" : "封存"}</button>}
          </div>)}
        </div>) : null; })}
    </div>
  );
}

const RATE_LABEL = { minWage: "當年度基本工資", proTaxThreshold: "9A/9B 本國籍起扣點", proTaxRate: "9A/9B 本國籍扣繳率 %", proTaxThresholdNR: "9A/9B 外國籍未滿183天起扣點", proTaxRateNR: "9A/9B 外國籍未滿183天扣繳率 %", proHealthThreshold: "9A/9B 補充保費門檻（單次）", healthRate: "補充保費費率 %", salaryTaxThreshold: "50 兼職（本國）起扣點", salaryTaxRate: "50 兼職（本國）扣繳率 %", salaryTaxRateNRLow: "50 非居住者 ≤ 1.5 倍基本工資 %", salaryTaxRateNR: "50 非居住者 > 1.5 倍基本工資 %" };
// ── 設定（管理員）：公司、部門、部門存檔信箱、代扣費率
function Settings({ supa, boot, reload }) {
  const [v, setV] = useState({ companies: boot.companies.join("\n"), departments: boot.departments.join("\n"), deptEmails: { ...boot.deptEmails }, rates: { ...boot.rates } });
  const [msg, setMsg] = useState(""), [busy, setBusy] = useState(false);
  const deps = v.departments.split("\n").map(x => x.trim()).filter(Boolean);
  const submit = async (e) => {
    e.preventDefault(); setBusy(true); setMsg("");
    try { await api.send(supa, "/settings", { ...v, companies: v.companies.split("\n"), departments: v.departments.split("\n") }, "PUT"); await reload(); setMsg("✅ 設定已儲存"); }
    catch (e2) { setMsg("❌ " + e2.message); } finally { setBusy(false); }
  };
  return (
    <form onSubmit={submit}>
      <h2 style={S.h2}>勞報設定</h2>
      <div style={S.card}><div style={S.grid}>
        <Field label="公司（一行一個）"><textarea rows={4} style={{ ...S.inp, fontFamily: "inherit" }} value={v.companies} onChange={e => setV({ ...v, companies: e.target.value })} /></Field>
        <Field label="部門（一行一個）"><textarea rows={4} style={{ ...S.inp, fontFamily: "inherit" }} value={v.departments} onChange={e => setV({ ...v, departments: e.target.value })} /></Field>
      </div></div>
      <div style={S.card}><h3 style={S.h3}>部門存檔 Email</h3><p style={{ ...S.hint, marginTop: 0 }}>新增勞報選了專案，就會自動帶入這個部門的信箱；勞方簽好的 PDF 會副本寄到這裡。</p>
        <div style={S.grid}>{deps.map(dep => <Field key={dep} label={dep}><input type="email" autoComplete="off" style={S.inp} value={v.deptEmails[dep] || ""} onChange={e => setV({ ...v, deptEmails: { ...v.deptEmails, [dep]: e.target.value } })} /></Field>)}</div></div>
      <div style={S.card}><h3 style={S.h3}>代扣費率與門檻</h3>
        <p style={{ ...S.hint, marginTop: 0 }}>改這裡會影響「沒有手動調整」的所有勞報試算與匯出金額。已匯款的單要固定金額，請在單上勾「手動調整代扣金額」。</p>
        <div style={S.grid}>{Object.keys(boot.defaultRates).map(k => <Field key={k} label={RATE_LABEL[k] || k}><input type="number" step="any" min="0" style={S.inp} value={v.rates[k] ?? ""} onChange={e => setV({ ...v, rates: { ...v.rates, [k]: e.target.value } })} /><span style={{ fontSize: 12, color: "#999" }}>預設 {boot.defaultRates[k]}</span></Field>)}</div></div>
      {msg && <p role="status" style={{ fontSize: 14 }}>{msg}</p>}
      <button style={S.btn} disabled={busy}>儲存設定</button>
    </form>
  );
}
