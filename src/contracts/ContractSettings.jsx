import { useEffect, useState } from "react";

// 合約用印設定（只有 admin）：公司、部門、印章、簽核人與代理人。
// 印章原圖不在這裡，之後放 Mac mini；這頁只記尺寸與保管人。
const DUTIES = [
  ["contract_clerk", "行政核對"], ["dept_head", "部門主管"], ["contract_finance", "財會"],
  ["contract_admin", "管理部"], ["chairman", "董事長"], ["seal_keeper", "印章保管人"],
];
const TABLES = ["companies", "departments", "seals", "user_departments", "user_duties", "duty_delegates"];
const S = {
  card: { background: "#fff", borderRadius: 16, padding: 20, marginBottom: 20, border: "1px solid #F0F0F0", boxShadow: "0 2px 12px rgba(0,0,0,0.06)" },
  h3: { fontSize: 15, fontWeight: 700, color: "#1a1a2e", margin: "0 0 12px" },
  hint: { fontSize: 12, color: "#777", margin: "0 0 12px", lineHeight: 1.6 },
  wrap: { overflowX: "auto" },
  table: { width: "100%", borderCollapse: "collapse", fontSize: 13 },
  th: { padding: "8px 10px", textAlign: "left", color: "#555", background: "#F8F9FA", whiteSpace: "nowrap" },
  td: { padding: "8px 10px", borderBottom: "1px solid #F5F5F5", color: "#444" },
  inp: { border: "1.5px solid #E8E8E8", borderRadius: 8, padding: "7px 10px", fontSize: 13, color: "#1a1a2e", background: "#fff", boxSizing: "border-box" },
  btn: { border: "none", background: "#1a1a2e", color: "#fff", padding: "8px 14px", borderRadius: 8, cursor: "pointer", fontSize: 13, whiteSpace: "nowrap" },
  del: { border: "1px solid #fcc", background: "#fff5f5", color: "#c33", padding: "4px 10px", borderRadius: 6, cursor: "pointer", fontSize: 12, whiteSpace: "nowrap" },
  row: { display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" },
};
// 台灣今天（YYYY-MM-DD），和資料庫 has_duty 用同一個時區
const today = () => new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Taipei" }).format(new Date());
const friendly = (e) =>
  e.code === "23505" ? "已經有相同的設定（一顆章只能有一位保管人）" :
  e.code === "23514" ? "內容格式不對，請檢查統編（8 碼）、尺寸（要大於 0、寬高都填）或日期" :
  e.code === "23503" ? "這筆設定還有其他資料在用，不能刪除" : e.message;

// 一列可編輯欄位；有改才出現「儲存」
function EditRow({ row, fields, lead, onSave, busy }) {
  const init = () => Object.fromEntries(fields.map(f => [f.key, row[f.key] ?? (f.type === "checkbox" ? false : "")]));
  const [v, setV] = useState(init);
  const saved = JSON.stringify(init());
  useEffect(() => setV(JSON.parse(saved)), [saved]); // 只有這列的資料真的變了才重設，存別列不會清掉這列沒存的修改
  const dirty = fields.some(f => v[f.key] !== init()[f.key]);
  const save = () => onSave(Object.fromEntries(fields.map(f => [f.key,
    f.type === "checkbox" ? v[f.key] : f.type === "number" ? (v[f.key] === "" ? null : Number(v[f.key])) : (String(v[f.key]).trim() || null)])));
  return (
    <tr>
      {lead.map((x, i) => <td key={i} style={{ ...S.td, fontWeight: i ? 400 : 600, whiteSpace: "nowrap" }}>{x}</td>)}
      {fields.map(f => (
        <td key={f.key} style={S.td}>
          {f.type === "checkbox"
            ? <input type="checkbox" aria-label={`${lead[0]} ${f.label}`} checked={v[f.key]} onChange={e => setV({ ...v, [f.key]: e.target.checked })} />
            : <input style={{ ...S.inp, width: f.width || 160 }} type={f.type || "text"} step={f.type === "number" ? "0.1" : undefined}
                aria-label={`${lead[0]} ${f.label}`} placeholder={f.placeholder} value={v[f.key]} onChange={e => setV({ ...v, [f.key]: e.target.value })} />}
        </td>
      ))}
      <td style={S.td}>{dirty && <button style={S.btn} disabled={busy} onClick={save}>儲存</button>}</td>
    </tr>
  );
}
const Table = ({ heads, children }) => (
  <div style={S.wrap}><table style={S.table}><thead><tr>{heads.map((h, i) => <th key={i} style={S.th}>{h}</th>)}</tr></thead><tbody>{children}</tbody></table></div>
);

// 電子用印開關
function Estamp({ row, companies, busy, solo, onSave }) {
  const [v, setV] = useState(row);
  const saved = JSON.stringify(row);
  useEffect(() => setV(JSON.parse(saved)), [saved]);
  const tog = (k, x) => setV({ ...v, [k]: v[k].includes(x) ? v[k].filter(y => y !== x) : [...v[k], x] });
  const box = (label, on, f) => <label key={label} style={{ ...S.row, gap: 6, fontSize: 13, cursor: "pointer" }}><input type="checkbox" checked={on} onChange={f} />{label}</label>;
  const dirty = ["two_people"].some(k => v[k] !== row[k]) || ["company_ids", "kinds"].some(k => [...v[k]].sort().join() !== [...row[k]].sort().join());
  const body = { two_people: v.two_people, company_ids: v.company_ids, kinds: v.kinds };
  return (
    <div style={{ ...S.card, border: `2px solid ${row.enabled ? "#15803D" : "#ddd"}` }}>
      <h3 style={S.h3}>電子用印：{row.enabled ? "開放中" : "關閉"}</h3>
      <p style={S.hint}>關閉後馬上不能再選電子、也不能再用印；已經蓋好的不受影響。</p>
      <div style={{ display: "grid", gap: 10, marginBottom: 12 }}>
        <div style={S.row}><b style={{ fontSize: 13 }}>公司</b>{companies.map(c => box(c.short_name, v.company_ids.includes(c.id), () => tog("company_ids", c.id)))}</div>
        <div style={S.row}><b style={{ fontSize: 13 }}>合約類型</b>{["制式", "非制式"].map(k => box(k, v.kinds.includes(k), () => tog("kinds", k)))}</div>
        {box("申請人和核准過的人不能用印（核准與用印分兩個人）", v.two_people, () => setV({ ...v, two_people: !v.two_people }))}
      </div>
      {v.two_people && solo && <p style={{ ...S.hint, color: "#B45309" }}>現在印章保管人同時是管理部或董事長關的唯一簽核人，這樣會蓋不了章。請先在下面把印章保管人換成另一個人。</p>}
      {!v.two_people && <p style={{ ...S.hint, color: "#C33" }}>沒有勾：同一個人可以從核准一路做到蓋章。</p>}
      <div style={S.row}>
        {dirty && <button style={S.btn} disabled={busy} onClick={() => onSave(body)}>儲存</button>}
        {row.enabled ? <button style={S.del} disabled={busy} onClick={() => onSave({ enabled: false })}>立刻關閉</button>
          : <button style={{ ...S.btn, opacity: dirty || !row.company_ids.length || !row.kinds.length ? 0.35 : 1 }} disabled={busy || dirty || !row.company_ids.length || !row.kinds.length} onClick={() => confirm("開放電子用印？\n之後保管人按下用印，系統就會蓋上真正的印章。") && onSave({ enabled: true })}>開放電子用印</button>}
        {!row.enabled && <span style={{ fontSize: 12, color: "#777" }}>先選公司與類型並儲存，才能開放</span>}
      </div>
    </div>
  );
}

export default function ContractSettings({ supa, users }) {
  const [db, setDb] = useState(null);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [duty, setDuty] = useState({ duty: "dept_head", user_id: "", scope: "" });
  const [del, setDel] = useState({ duty_id: "", delegate_id: "", starts_on: today(), ends_on: today() });

  const load = async () => {
    const res = await Promise.all(TABLES.map(t => supa.from(t).select("*").order("id")));
    const bad = res.find(r => r.error);
    if (bad) {
      setError(["42P01", "PGRST205"].includes(bad.error.code) ? "資料庫還沒執行第 1 期 SQL（20261130000000_contract_phase1.sql），執行後重新整理即可。" : "讀取失敗：" + bad.error.message);
      return;
    }
    setError("");
    const { data: estamp } = await supa.from("contract_estamp_settings").select("*").maybeSingle(); // 還沒執行電子用印的 SQL 就沒有這張卡
    setDb({ ...Object.fromEntries(TABLES.map((t, i) => [t, res[i].data])), estamp });
  };
  useEffect(() => { load(); }, []);

  // 寫入後要求回傳資料列；0 列＝被 RLS 擋掉，不能當成成功
  const run = async (query) => {
    setBusy(true);
    try {
      const { data, error: e } = await query.select();
      if (e) { alert("❌ " + friendly(e)); return false; }
      if (!data?.length) { alert("❌ 沒有存進去，可能沒有權限或資料已被刪除"); await load(); return false; }
      await load();
      return true;
    } finally { setBusy(false); }
  };

  if (error) return <div style={S.card}><h3 style={S.h3}>🔏 合約設定</h3><div style={{ color: "#B45309", fontSize: 14 }}>{error}</div></div>;
  if (!db) return <div style={{ color: "#888" }}>載入中⋯</div>;

  const active = users.filter(u => u.active);
  const userName = (id) => { const u = users.find(x => x.id === id); return u ? u.name + (u.active ? "" : "（已停用）") : `帳號 ${id}`; };
  const company = (id) => db.companies.find(c => c.id === id)?.short_name || "";
  const sealName = (id) => { const s = db.seals.find(x => x.id === id); return s ? `${company(s.company_id)} ${s.kind}` : ""; };
  const deptName = (id) => { const d = db.departments.find(x => x.id === id); return d ? `${d.code} ${d.name}` : ""; };
  const dutyName = (d) => [DUTIES.find(x => x[0] === d.duty)?.[1], d.dept_id ? deptName(d.dept_id) : "", d.seal_id ? sealName(d.seal_id) : ""].filter(Boolean).join("・");
  const needScope = duty.duty === "dept_head" || duty.duty === "seal_keeper";
  const t = today();
  const state = (g) => g.ends_on < t ? "已結束" : g.starts_on > t ? "未開始" : "代理中";

  // 上線前還缺什麼
  const missing = [];
  for (const d of db.departments.filter(x => x.active)) {
    if (!d.sheet_tab) missing.push(`${d.code} 的登記表分頁`);
    if (!db.user_duties.some(x => x.duty === "dept_head" && x.dept_id === d.id)) missing.push(`${d.code} 的部門主管`);
  }
  for (const k of ["contract_finance", "contract_admin", "chairman"])
    if (!db.user_duties.some(x => x.duty === k)) missing.push(DUTIES.find(x => x[0] === k)[1]);
  for (const s of db.seals.filter(x => x.active)) {
    if (!s.width_mm) missing.push(`${sealName(s.id)}尺寸`);
    if (!db.user_duties.some(x => x.seal_id === s.id)) missing.push(`${sealName(s.id)}保管人`);
  }
  for (const d of db.user_duties) if (!users.find(u => u.id === d.user_id)?.active) missing.push(`${dutyName(d)}的人已停用，要換人`);

  const setUserDept = (u, deptId) => {
    const cur = db.user_departments.find(x => x.user_id === u.id);
    if (!deptId) return cur && run(supa.from("user_departments").delete().eq("id", cur.id));
    return run(cur ? supa.from("user_departments").update({ dept_id: Number(deptId) }).eq("id", cur.id)
                   : supa.from("user_departments").insert({ user_id: u.id, dept_id: Number(deptId) }));
  };
  const addDuty = async () => {
    const ok = await run(supa.from("user_duties").insert({
      duty: duty.duty, user_id: Number(duty.user_id),
      dept_id: duty.duty === "dept_head" ? Number(duty.scope) : null,
      seal_id: duty.duty === "seal_keeper" ? Number(duty.scope) : null,
    }));
    if (ok) setDuty({ ...duty, user_id: "", scope: "" });
  };
  const addDelegate = async () => {
    const ok = await run(supa.from("duty_delegates").insert({ ...del, duty_id: Number(del.duty_id), delegate_id: Number(del.delegate_id) }));
    if (ok) setDel({ ...del, duty_id: "", delegate_id: "" });
  };
  const removeDuty = (d) => {
    const n = db.duty_delegates.filter(g => g.duty_id === d.id).length;
    if (confirm(`移除「${userName(d.user_id)}」的「${dutyName(d)}」？${n ? `\n底下 ${n} 筆代理也會一起移除。` : ""}`)) run(supa.from("user_duties").delete().eq("id", d.id));
  };
  const dutyOrder = [...db.user_duties].sort((a, b) => DUTIES.findIndex(x => x[0] === a.duty) - DUTIES.findIndex(x => x[0] === b.duty) || a.id - b.id);
  const delDuty = db.user_duties.find(d => d.id === Number(del.duty_id));

  return (
    <div>
      <h2 style={{ fontSize: 22, fontWeight: 700, color: "#1a1a2e", marginTop: 0 }}>🔏 合約設定</h2>
      <div style={{ ...S.card, background: missing.length ? "#FFFBEB" : "#F0FDF4" }}>
        <h3 style={S.h3}>{missing.length ? `上線前還缺 ${missing.length} 項` : "✅ 必要設定都齊了"}</h3>
        {missing.length > 0 && <div style={{ fontSize: 13, color: "#92400E", lineHeight: 1.8 }}>{missing.join("、")}</div>}
      </div>

      {db.estamp && <Estamp row={db.estamp} companies={db.companies.filter(c => c.seal_enabled)} busy={busy} onSave={p => run(supa.from("contract_estamp_settings").update(p).eq("id", 1))}
        solo={db.seals.filter(s => s.active).every(s => { const k = db.user_duties.find(d => d.seal_id === s.id); return k && ["contract_admin", "chairman"].some(x => db.user_duties.filter(d => d.duty === x).every(d => d.user_id === k.user_id)); })} />}

      <div style={S.card}>
        <h3 style={S.h3}>公司</h3>
        <Table heads={["簡稱", "合約用印", "全名", "統編", ""]}>
          {db.companies.map(c => <EditRow key={c.id} row={c} busy={busy} lead={[c.short_name, c.seal_enabled ? "開放" : "不開放"]}
            fields={[{ key: "full_name", label: "全名", width: 240 }, { key: "tax_id", label: "統編", width: 110 }]}
            onSave={p => run(supa.from("companies").update(p).eq("id", c.id))} />)}
        </Table>
      </div>

      <div style={S.card}>
        <h3 style={S.h3}>部門</h3>
        <p style={S.hint}>代碼是合約編號的開頭。登記表分頁要和「NEW合約編號表」的分頁名稱一字不差。</p>
        <Table heads={["代碼", "部門名稱", "登記表分頁", "啟用", ""]}>
          {db.departments.map(d => <EditRow key={d.id} row={d} busy={busy} lead={[d.code]}
            fields={[{ key: "name", label: "名稱" }, { key: "sheet_tab", label: "登記表分頁", width: 200, placeholder: "還沒確認" }, { key: "active", label: "啟用", type: "checkbox" }]}
            onSave={p => run(supa.from("departments").update(p).eq("id", d.id))} />)}
        </Table>
      </div>

      <div style={S.card}>
        <h3 style={S.h3}>印章尺寸</h3>
        <p style={S.hint}>量蓋出來的印面，單位公釐，可到小數一位。保管人在下面「簽核人」指定；印章圖檔不會放在這裡。</p>
        <Table heads={["印章", "寬 mm", "高 mm", "啟用", ""]}>
          {db.seals.map(s => <EditRow key={s.id} row={s} busy={busy} lead={[sealName(s.id)]}
            fields={[{ key: "width_mm", label: "寬", type: "number", width: 90 }, { key: "height_mm", label: "高", type: "number", width: 90 }, { key: "active", label: "啟用", type: "checkbox" }]}
            onSave={p => run(supa.from("seals").update(p).eq("id", s.id))} />)}
        </Table>
      </div>

      <div style={S.card}>
        <h3 style={S.h3}>簽核人</h3>
        <div style={{ ...S.row, marginBottom: 12 }}>
          <select aria-label="職務" style={S.inp} value={duty.duty} onChange={e => setDuty({ ...duty, duty: e.target.value, scope: "" })}>
            {DUTIES.map(([k, v]) => <option key={k} value={k}>{v}</option>)}
          </select>
          {needScope && (
            <select aria-label="範圍" style={S.inp} value={duty.scope} onChange={e => setDuty({ ...duty, scope: e.target.value })}>
              <option value="">{duty.duty === "dept_head" ? "選部門" : "選印章"}</option>
              {(duty.duty === "dept_head" ? db.departments : db.seals).filter(x => x.active).map(x =>
                <option key={x.id} value={x.id}>{duty.duty === "dept_head" ? deptName(x.id) : sealName(x.id)}</option>)}
            </select>
          )}
          <select aria-label="簽核人" style={S.inp} value={duty.user_id} onChange={e => setDuty({ ...duty, user_id: e.target.value })}>
            <option value="">選人</option>{active.map(u => <option key={u.id} value={u.id}>{u.name}</option>)}
          </select>
          <button style={{ ...S.btn, opacity: !duty.user_id || (needScope && !duty.scope) ? 0.4 : 1 }} disabled={busy || !duty.user_id || (needScope && !duty.scope)} onClick={addDuty}>＋ 加入</button>
        </div>
        <Table heads={["職務", "簽核人", ""]}>
          {dutyOrder.map(d => (
            <tr key={d.id}><td style={{ ...S.td, fontWeight: 600 }}>{dutyName(d)}</td><td style={S.td}>{userName(d.user_id)}</td>
              <td style={S.td}><button style={S.del} disabled={busy} onClick={() => removeDuty(d)}>移除</button></td></tr>
          ))}
          {!dutyOrder.length && <tr><td style={S.td} colSpan={3}>還沒有指定簽核人</td></tr>}
        </Table>
      </div>

      <div style={S.card}>
        <h3 style={S.h3}>代理人</h3>
        <p style={S.hint}>起訖日都含當天（台灣時間）。代理人不能再轉代理；本人帳號停用時代理也會失效。</p>
        <div style={{ ...S.row, marginBottom: 12 }}>
          <select aria-label="代理的職務" style={S.inp} value={del.duty_id} onChange={e => setDel({ ...del, duty_id: e.target.value, delegate_id: "" })}>
            <option value="">選職務</option>{dutyOrder.map(d => <option key={d.id} value={d.id}>{dutyName(d)}（{userName(d.user_id)}）</option>)}
          </select>
          <select aria-label="代理人" style={S.inp} value={del.delegate_id} onChange={e => setDel({ ...del, delegate_id: e.target.value })}>
            <option value="">選代理人</option>{active.filter(u => u.id !== delDuty?.user_id).map(u => <option key={u.id} value={u.id}>{u.name}</option>)}
          </select>
          <input aria-label="代理起日" style={S.inp} type="date" value={del.starts_on} onChange={e => setDel({ ...del, starts_on: e.target.value })} />
          <span>～</span>
          <input aria-label="代理迄日" style={S.inp} type="date" value={del.ends_on} onChange={e => setDel({ ...del, ends_on: e.target.value })} />
          {(() => { const off = busy || !del.duty_id || !del.delegate_id || !del.starts_on || !del.ends_on || del.ends_on < del.starts_on;
            return <button style={{ ...S.btn, opacity: off ? 0.4 : 1 }} disabled={off} onClick={addDelegate}>＋ 加入</button>; })()}
        </div>
        <Table heads={["職務", "本人", "代理人", "期間", "狀態", ""]}>
          {db.duty_delegates.map(g => { const d = db.user_duties.find(x => x.id === g.duty_id); return d && (
            <tr key={g.id}><td style={{ ...S.td, fontWeight: 600 }}>{dutyName(d)}</td><td style={S.td}>{userName(d.user_id)}</td><td style={S.td}>{userName(g.delegate_id)}</td>
              <td style={{ ...S.td, whiteSpace: "nowrap" }}>{g.starts_on} ～ {g.ends_on}</td><td style={S.td}>{state(g)}</td>
              <td style={S.td}><button style={S.del} disabled={busy} onClick={() => confirm("移除這筆代理？") && run(supa.from("duty_delegates").delete().eq("id", g.id))}>移除</button></td></tr>
          ); })}
          {!db.duty_delegates.length && <tr><td style={S.td} colSpan={6}>目前沒有代理</td></tr>}
        </Table>
      </div>

      <div style={S.card}>
        <h3 style={S.h3}>每個人的預設部門</h3>
        <p style={S.hint}>申請合約時預設帶入的部門，申請人可以改選別的；部門決定編號開頭和送給哪位主管。選了就直接儲存。</p>
        <Table heads={["姓名", "公司", "部門"]}>
          {active.map(u => (
            <tr key={u.id}><td style={{ ...S.td, fontWeight: 600 }}>{u.name}</td><td style={S.td}>{u.company}</td>
              <td style={S.td}><select aria-label={`${u.name} 部門`} style={S.inp} disabled={busy} value={db.user_departments.find(x => x.user_id === u.id)?.dept_id || ""} onChange={e => setUserDept(u, e.target.value)}>
                <option value="">未指定</option>
                {db.departments.filter(d => d.active || db.user_departments.some(x => x.user_id === u.id && x.dept_id === d.id)).map(d => <option key={d.id} value={d.id}>{deptName(d.id)}</option>)}
              </select></td></tr>
          ))}
        </Table>
      </div>
    </div>
  );
}
