// 組織圖：每個人的部門、直屬主管、職稱（存 user_org，只有管理員能改，資料庫 org_set 也會擋）
// 直屬主管會用在合約用印「部門主管」關卡：有設就由他簽、通知信寄給他；沒設才用合約設定的部門主管
import { useEffect, useMemo, useState } from "react";

const S = {
  card: { background: "#fff", borderRadius: 16, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,0.06)", marginBottom: 16 },
  h2: { fontSize: 22, fontWeight: 700, color: "#1a1a2e", margin: "0 0 16px" },
  h3: { fontSize: 16, fontWeight: 700, color: "#1a1a2e", margin: "0 0 12px" },
  hint: { fontSize: 13, color: "#777", lineHeight: 1.7 },
  inp: { border: "1px solid #ddd", borderRadius: 8, padding: "6px 8px", fontSize: 13, background: "#fff", minWidth: 0, width: "100%", boxSizing: "border-box" },
  th: { padding: "8px 10px", textAlign: "left", color: "#555", fontWeight: 600, borderBottom: "2px solid #F0F0F0", fontSize: 13, whiteSpace: "nowrap" },
  td: { padding: "6px 10px", borderBottom: "1px solid #F6F6F6", fontSize: 13, verticalAlign: "middle" },
};

export default function Org({ supa, users }) {
  const [depts, setDepts] = useState([]), [org, setOrg] = useState({}), [err, setErr] = useState(""), [busy, setBusy] = useState(null), [msg, setMsg] = useState("");
  const people = useMemo(() => (users || []).filter(u => u.active).sort((a, b) => a.id - b.id), [users]);
  const load = async () => {
    const [{ data: d, error: e1 }, { data: o, error: e2 }] = await Promise.all([
      supa.from("departments").select("id,code,name").order("id"), supa.from("user_org").select("*")]);
    if (e1 || e2) { setErr((e1 || e2).message.includes("user_org") ? "資料庫還沒更新組織圖，請先執行 SQL。" : (e1 || e2).message); return; }
    setDepts(d || []); setOrg(Object.fromEntries((o || []).map(x => [x.user_id, x])));
  };
  useEffect(() => { load(); }, []);
  const dept = (id) => depts.find(d => d.id === id)?.name || "";
  const save = async (u, patch) => {
    const cur = org[u.id] || {}, next = { dept_id: cur.dept_id ?? null, manager_id: cur.manager_id ?? null, title: cur.title ?? "", ...patch };
    setBusy(u.id); setMsg("");
    const { error } = await supa.rpc("org_set", { p_user: u.id, p_dept: next.dept_id, p_manager: next.manager_id, p_title: next.title || null });
    setBusy(null);
    if (error) { alert("❌ " + error.message); await load(); return; }
    setOrg(o => ({ ...o, [u.id]: { ...cur, user_id: u.id, ...next } })); setMsg(`已儲存 ${u.name}`);
  };
  // 樹：最上層＝沒有主管（或主管已停用）的人
  const kids = useMemo(() => { const m = {}; for (const u of people) { const b = org[u.id]?.manager_id; const k = b && people.some(p => p.id === b) ? b : 0; (m[k] ||= []).push(u); } return m; }, [people, org]);
  const Node = ({ u, depth }) => (
    <li style={{ margin: "6px 0" }}>
      <span style={{ display: "inline-block", border: "1px solid #E5E7EB", borderRadius: 10, padding: "6px 12px", background: depth ? "#fff" : "#F5F3FF" }}>
        <b style={{ color: "#1a1a2e" }}>{u.name}</b>
        {(org[u.id]?.title || org[u.id]?.dept_id) && <span style={{ color: "#777", fontSize: 12, marginLeft: 8 }}>{[dept(org[u.id]?.dept_id), org[u.id]?.title].filter(Boolean).join("・")}</span>}
      </span>
      {kids[u.id]?.length > 0 && <ul style={{ listStyle: "none", paddingLeft: 28, borderLeft: "1px dashed #D1D5DB", marginLeft: 14 }}>{kids[u.id].map(k => <Node key={k.id} u={k} depth={depth + 1} />)}</ul>}
    </li>
  );
  if (err) return <div style={S.card}><h2 style={S.h2}>🧭 組織圖</h2><p style={{ color: "#B45309" }}>{err}</p></div>;
  return (
    <div>
      <h2 style={S.h2}>🧭 組織圖</h2>
      <div style={S.card}>
        <h3 style={S.h3}>人員與直屬主管</h3>
        <p style={{ ...S.hint, marginTop: 0 }}>選完就會儲存。合約用印的「部門主管」關卡會由申請人的直屬主管簽核，審核通知信也寄給他；沒設直屬主管的人，照合約設定裡的部門主管。新同事請先到「帳號管理」新增帳號。</p>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 560 }}>
            <thead><tr>{["姓名", "部門", "職稱", "直屬主管"].map(h => <th key={h} style={S.th}>{h}</th>)}</tr></thead>
            <tbody>
              {people.map(u => { const o = org[u.id] || {}; return (
                <tr key={u.id} style={{ opacity: busy === u.id ? 0.5 : 1 }}>
                  <td style={{ ...S.td, fontWeight: 600, whiteSpace: "nowrap" }}>{u.name}</td>
                  <td style={S.td}><select aria-label={`${u.name} 的部門`} style={S.inp} value={o.dept_id ?? ""} disabled={busy === u.id} onChange={e => save(u, { dept_id: e.target.value ? Number(e.target.value) : null })}><option value="">（未設定）</option>{depts.map(d => <option key={d.id} value={d.id}>{d.name}</option>)}</select></td>
                  <td style={S.td}><input aria-label={`${u.name} 的職稱`} style={S.inp} defaultValue={o.title || ""} key={`${u.id}-${o.title || ""}`} maxLength={50} placeholder="例如：經理" disabled={busy === u.id} onBlur={e => e.target.value.trim() !== (o.title || "") && save(u, { title: e.target.value.trim() })} onKeyDown={e => e.key === "Enter" && e.target.blur()} /></td>
                  <td style={S.td}><select aria-label={`${u.name} 的直屬主管`} style={S.inp} value={o.manager_id ?? ""} disabled={busy === u.id} onChange={e => save(u, { manager_id: e.target.value ? Number(e.target.value) : null })}><option value="">（沒有／最上層）</option>{people.filter(p => p.id !== u.id).map(p => <option key={p.id} value={p.id}>{p.name}</option>)}</select></td>
                </tr>); })}
            </tbody>
          </table>
        </div>
        <div aria-live="polite" style={{ ...S.hint, minHeight: 20, marginTop: 8, color: "#15803D" }}>{msg}</div>
      </div>
      <div style={S.card}>
        <h3 style={S.h3}>組織圖</h3>
        <ul style={{ listStyle: "none", padding: 0, margin: 0 }}>{(kids[0] || []).map(u => <Node key={u.id} u={u} depth={0} />)}</ul>
      </div>
    </div>
  );
}
