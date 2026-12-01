import { lazy, Suspense, useEffect, useState } from "react";
import { FILES_URL, fetchContract, fetchSlip, imagesToPdf, uploadPdf } from "./files.js";
const PdfMarks = lazy(() => import("./PdfMarks.jsx"));

// 合約用印（第 2A 期）：申請、簽核、紙本用印、廠商用印、歸檔、簽收。
// 規則都在資料庫函式 contract_*，這頁只負責顯示與呼叫；每次都帶 rev，別人先改過就會被擋。
const STEP = { dept_head: "部門主管", contract_finance: "財會", contract_admin: "管理部", chairman: "董事長", seal_keeper: "用印", applicant: "申請人" };
const COLOR = { 草稿: "#777", 簽核中: "#1D4ED8", 律師審閱中: "#7C3AED", 退回: "#C33", 待用印: "#B45309", 待廠商用印: "#B45309", 待歸檔: "#B45309", 已歸檔: "#15803D", 已簽收: "#15803D", 作廢: "#999" };
const S = {
  card: { background: "#fff", borderRadius: 16, padding: 20, marginBottom: 20, border: "1px solid #F0F0F0", boxShadow: "0 2px 12px rgba(0,0,0,0.06)" },
  h2: { fontSize: 22, fontWeight: 700, color: "#1a1a2e", margin: "0 0 12px" },
  h3: { fontSize: 15, fontWeight: 700, color: "#1a1a2e", margin: "0 0 12px" },
  hint: { fontSize: 13, color: "#777", lineHeight: 1.6 },
  inp: { border: "1.5px solid #E8E8E8", borderRadius: 8, padding: "8px 10px", fontSize: 14, color: "#1a1a2e", background: "#fff", boxSizing: "border-box", width: "100%" },
  lbl: { fontSize: 12, fontWeight: 600, color: "#666", marginBottom: 4, display: "block" },
  btn: { border: "none", background: "#1a1a2e", color: "#fff", padding: "9px 16px", borderRadius: 8, cursor: "pointer", fontSize: 14, whiteSpace: "nowrap" },
  btn2: { border: "1px solid #ddd", background: "#fff", color: "#444", padding: "8px 14px", borderRadius: 8, cursor: "pointer", fontSize: 14, whiteSpace: "nowrap" },
  row: { display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" },
  grid: { display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(220px,1fr))", gap: 12, marginBottom: 12 },
};
const FORM = { dept_id: "", title: "", counterparty: "", starts_on: "", ends_on: "", summary: "", company_ids: [], seal_ids: [], kind: "非制式", seal_mode: "紙本", vendor_signed: false, copies: 1, is_final: false, file_name: "", file_sha256: "", marks: [] };
const Field = ({ label, children }) => <label style={{ display: "block" }}><span style={S.lbl}>{label}</span>{children}</label>;
const Check = ({ label, checked, onChange }) => <label style={{ ...S.row, gap: 6, fontSize: 14, color: "#444", cursor: "pointer" }}><input type="checkbox" checked={!!checked} onChange={e => onChange(e.target.checked)} />{label}</label>;
const Pick = ({ label, value, options, onChange }) => (
  <Field label={label}><select aria-label={label} style={S.inp} value={value || ""} onChange={e => onChange(e.target.value)}><option value="">請選</option>{options.map(o => <option key={o}>{o}</option>)}</select></Field>
);
const Badge = ({ c }) => <span style={{ color: COLOR[c.status], border: `1px solid ${COLOR[c.status]}`, borderRadius: 20, padding: "2px 10px", fontSize: 12, whiteSpace: "nowrap" }}>{c.status}{["簽核中", "退回"].includes(c.status) && c.step ? `・${STEP[c.step]}` : ""}</span>;
const when = (t) => new Date(t).toLocaleString("zh-TW", { timeZone: "Asia/Taipei", hour12: false, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" });
const CHECK_TEXT = { mode_ok: "已確認用印方式", violation: "違約條款", lawyer_back: "律師發還", send_finance: "加送財會", send_chairman: "加送董事長", kind: "收付", period_ok: "已確認合約期間" };
const checksText = (k) => Object.entries(k || {}).filter(([, v]) => v !== false && v !== "").map(([a, v]) => CHECK_TEXT[a] ? (v === true ? CHECK_TEXT[a] : `${CHECK_TEXT[a]}：${v}`) : "").filter(Boolean).join("、");

// 下載合約檔；回傳 {buf, error}
function useContractFile(supa, c) {
  const [st, setSt] = useState({});
  useEffect(() => {
    setSt({});
    if (!c?.id || !c.file_sha256) return;
    const ab = new AbortController();
    fetchContract(supa, c, ab.signal).then(buf => setSt({ buf, sha: c.file_sha256 })).catch(e => { if (!ab.signal.aborted) setSt({ error: e.message }); });
    return () => ab.abort();
  }, [c?.id, c?.file_sha256]);
  return st.sha && st.sha !== c?.file_sha256 ? {} : st; // 換檔的那一刻不要拿到舊檔
}

// 申請／修改表單
function Form({ supa, sealName, c, companies, seals, departments, myDept, onSave, onCancel, busy }) {
  const [v, setV] = useState(() => c ? Object.fromEntries(Object.keys(FORM).map(k => [k, c[k] ?? FORM[k]])) : { ...FORM, dept_id: departments.some(d => d.id === myDept && d.active) ? myDept : "" });
  const [reading, setReading] = useState(false);
  const set = (p) => setV(x => ({ ...x, ...p }));
  const toggle = (arr, id) => arr.includes(id) ? arr.filter(x => x !== id) : [...arr, id];
  // 取消印章時，它的框位一起拿掉
  const setSeals = (seal_ids, more = {}) => set({ ...more, seal_ids, marks: v.marks.filter(m => seal_ids.includes(m.seal_id)) });
  const setCompany = (id) => {
    const company_ids = toggle(v.company_ids, id);
    setSeals(v.seal_ids.filter(s => company_ids.includes(seals.find(x => x.id === s)?.company_id)), { company_ids });
  };
  const old = useContractFile(supa, c);
  const [fresh, setFresh] = useState(null);
  const buf = fresh || (v.file_sha256 && v.file_sha256 === c?.file_sha256 ? old.buf : null);
  const pickFile = async (e) => {
    const input = e.target, fs = [...(input.files || [])];
    if (!fs.length) return;
    const pdf = fs.every(f => f.type === "application/pdf"), img = fs.every(f => ["image/jpeg", "image/png"].includes(f.type));
    if (!(pdf && fs.length === 1) && !img) { alert("請選一個 PDF，或一到多張 JPG／PNG（依選取順序成頁）"); input.value = ""; return; }
    setReading(true);
    try {
      const b = pdf ? await fs[0].arrayBuffer() : await imagesToPdf(fs);
      const { sha256 } = await uploadPdf(supa, b);
      // 換成不同的檔，舊的框位就不能沿用
      setV(x => ({ ...x, file_name: pdf ? fs[0].name : fs[0].name.replace(/\.[^.]+$/, "") + ".pdf", file_sha256: sha256, is_final: false, marks: x.file_sha256 === sha256 ? x.marks : [] }));
      setFresh(b);
    } catch (err) { alert("❌ " + err.message); } finally { setReading(false); input.value = ""; }
  };
  const off = busy || reading || !v.title.trim() || !v.dept_id;
  const locked = !!c && (c.status !== "草稿" || c.round > 0); // 送出過就有編號，部門不能再換
  return (
    <div style={S.card}>
      <h3 style={S.h3}>{c ? `修改：${c.title}` : "申請用印"}</h3>
      {c?.status === "退回" && <p style={{ ...S.hint, color: "#92400E" }}>只改合約名稱或摘要，送出後會回到「{STEP[c.step]}」；改其他內容會從部門主管重新簽。</p>}
      <div style={S.grid}>
        <Field label="合約名稱"><input style={S.inp} value={v.title} onChange={e => set({ title: e.target.value })} /></Field>
        <Field label="對象"><input style={S.inp} value={v.counterparty} onChange={e => set({ counterparty: e.target.value })} /></Field>
        <Field label="期間起"><input type="date" style={S.inp} value={v.starts_on} onChange={e => set({ starts_on: e.target.value })} /></Field>
        <Field label="期間迄"><input type="date" style={S.inp} value={v.ends_on} onChange={e => set({ ends_on: e.target.value })} /></Field>
        <Field label={locked ? "部門（送出過不能換）" : "部門"}><select aria-label="部門" style={S.inp} disabled={locked} value={v.dept_id} onChange={e => set({ dept_id: Number(e.target.value) || "" })}>
          {!v.dept_id && <option value="">請選</option>}
          {departments.filter(d => d.active || d.id === v.dept_id).map(d => <option key={d.id} value={d.id}>{d.code} {d.name}</option>)}</select></Field>
        <Field label="合約類型"><select style={S.inp} value={v.kind} onChange={e => set({ kind: e.target.value })}><option>非制式</option><option>制式</option></select></Field>
        <Field label="用印方式"><select style={S.inp} value={v.seal_mode} onChange={e => set({ seal_mode: e.target.value })}><option>紙本</option><option value="電子" disabled>電子（還沒開放）</option></select></Field>
        <Field label="份數"><input type="number" min="1" max="99" style={S.inp} value={v.copies} onChange={e => set({ copies: e.target.value })} /></Field>
      </div>
      <Field label="摘要"><textarea rows={3} style={{ ...S.inp, marginBottom: 12, fontFamily: "inherit" }} value={v.summary} onChange={e => set({ summary: e.target.value })} /></Field>
      <span style={S.lbl}>公司與印章</span>
      {companies.filter(x => x.seal_enabled).map(co => (
        <div key={co.id} style={{ ...S.row, gap: 16, marginBottom: 8 }}>
          <Check label={co.short_name} checked={v.company_ids.includes(co.id)} onChange={() => setCompany(co.id)} />
          {v.company_ids.includes(co.id) && seals.filter(s => s.company_id === co.id && s.active).map(s =>
            <Check key={s.id} label={s.kind} checked={v.seal_ids.includes(s.id)} onChange={() => setSeals(toggle(v.seal_ids, s.id))} />)}
        </div>
      ))}
      <div style={{ margin: "12px 0" }}>
        <span style={S.lbl}>合約檔（A4 的 PDF，或 JPG／PNG 掃描檔）</span>
        <input type="file" multiple accept="application/pdf,image/jpeg,image/png" aria-label="合約檔" disabled={reading || !FILES_URL} onChange={pickFile} />
        <div style={S.hint}>{!FILES_URL ? "檔案服務還沒接上，先不能上傳。" : reading ? "上傳與檢查中⋯" : v.file_name ? `目前：${v.file_name}` : "還沒選檔"}</div>
        {!fresh && old.error && v.file_sha256 && <div style={{ color: "#C33", fontSize: 13 }}>{old.error}</div>}
        {buf && <div style={{ marginTop: 12 }}><span style={S.lbl}>用印位置（每顆章至少放一個）</span>
          <Suspense fallback="載入中⋯"><PdfMarks buf={buf} marks={v.marks} seals={seals.filter(x => v.seal_ids.includes(x.id))} sealName={sealName} onChange={marks => set({ marks })} /></Suspense></div>}
      </div>
      <div style={{ ...S.row, gap: 16, marginBottom: 16 }}>
        <Check label="對方已先用印" checked={v.vendor_signed} onChange={x => set({ vendor_signed: x })} />
        <Check label="用印合約為最終版本" checked={v.is_final} onChange={x => set({ is_final: x })} />
      </div>
      <div style={S.row}>
        <button style={{ ...S.btn, opacity: off || !v.is_final ? 0.4 : 1 }} disabled={off || !v.is_final} onClick={() => onSave(v, true)}>送出簽核</button>
        <button style={{ ...S.btn2, opacity: off ? 0.4 : 1 }} disabled={off} onClick={() => onSave(v, false)}>存草稿</button>
        <button style={S.btn2} disabled={busy} onClick={onCancel}>取消</button>
      </div>
    </div>
  );
}

// 簽核：每關各自的勾選項目
function Sign({ c, busy, seen, onAct }) {
  const [k, setK] = useState({});
  const [comment, setComment] = useState("");
  const set = (p) => setK(x => ({ ...x, ...p }));
  const odd = c.kind === "非制式", lawyer = c.status === "律師審閱中";
  const viol = <Pick label="違約條款" value={k.violation} options={["無", "已修正"]} onChange={x => set({ violation: x })} />;
  return (
    <div style={{ ...S.card, border: "2px solid #1D4ED8" }}>
      <h3 style={S.h3}>輪到你簽：{STEP[c.step]}</h3>
      <div style={{ display: "grid", gap: 10, maxWidth: 420, marginBottom: 12 }}>
        {c.step === "dept_head" && <>
          <Check label={`確認用印方式：${c.seal_mode}`} checked={k.mode_ok} onChange={x => set({ mode_ok: x })} />
          {odd && viol}
          {lawyer && <Field label="律師發還日期"><input type="date" style={S.inp} value={k.lawyer_back || ""} onChange={e => set({ lawyer_back: e.target.value })} /></Field>}
          {!odd && <><Check label="加送財會" checked={k.send_finance} onChange={x => set({ send_finance: x })} /><Check label="加送董事長" checked={k.send_chairman} onChange={x => set({ send_chairman: x })} /></>}
        </>}
        {c.step === "contract_finance" && <Pick label="收付" value={k.kind} options={["付款", "收款", "略"]} onChange={x => set({ kind: x })} />}
        {c.step === "contract_admin" && <><Check label={`確認合約期間：${c.starts_on} ～ ${c.ends_on}`} checked={k.period_ok} onChange={x => set({ period_ok: x })} />{odd && viol}</>}
        {c.step === "chairman" && viol}
        <Field label="意見（退回必填）"><textarea aria-label="意見" rows={2} style={{ ...S.inp, fontFamily: "inherit" }} value={comment} onChange={e => setComment(e.target.value)} /></Field>
      </div>
      <div style={S.row}>
        <button style={{ ...S.btn, opacity: seen ? 1 : 0.4 }} disabled={busy || !seen} onClick={() => onAct("核准", k, comment)}>核准</button>
        {!seen && <span style={S.hint}>合約檔打開後才能核准</span>}
        <button style={{ ...S.btn2, color: "#C33", opacity: comment.trim() ? 1 : 0.4 }} disabled={busy || !comment.trim()} onClick={() => onAct("退回", {}, comment)}>退回</button>
        {c.step === "dept_head" && odd && !lawyer && <button style={S.btn2} disabled={busy} onClick={() => onAct("送律師", {}, comment)}>送律師</button>}
      </div>
    </div>
  );
}

export default function Contracts({ supa, currentUser }) {
  const [db, setDb] = useState(null);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [view, setView] = useState({ name: "list" }); // list／form／detail
  const [tab, setTab] = useState("todo");
  const [text, setText] = useState("");

  const load = async () => {
    const res = await Promise.all([
      supa.from("contracts").select("*").order("id", { ascending: false }).limit(1000),
      supa.from("companies").select("*").order("sort"), supa.from("seals").select("*").order("id"),
      supa.from("departments").select("*").order("sort"), supa.rpc("contract_todo"), supa.rpc("contract_people"), supa.rpc("has_duty", { p_duty: "contract_admin" }),
      supa.from("user_departments").select("dept_id").eq("user_id", currentUser.id),
    ]);
    const bad = res.find(r => r.error);
    if (bad) {
      setError(["42P01", "PGRST202", "PGRST205"].includes(bad.error.code) ? "資料庫還沒執行第 2A 期 SQL（20261201000000_contract_phase2a.sql），執行後重新整理即可。" : "讀取失敗：" + bad.error.message);
      return null;
    }
    const [contracts, companies, seals, departments, todo, people, isAdm, mine] = res.map(r => r.data);
    setError("");
    setDb({ contracts, companies, seals, departments, todo, people, isAdm: isAdm === true, myDept: mine[0]?.dept_id });
    return contracts;
  };
  useEffect(() => { load(); }, []);

  const [steps, setSteps] = useState([]);
  const openId = view.name === "detail" ? view.id : null;
  const openC = db?.contracts.find(x => x.id === openId);
  const file = useContractFile(supa, openC);
  const [seenSha, setSeenSha] = useState("");
  const [regError, setRegError] = useState("");
  const openRev = db?.contracts.find(x => x.id === openId)?.rev;
  useEffect(() => {
    setSeenSha("");
  }, [openId]);
  useEffect(() => {
    setSteps([]);
    if (!openId) return;
    let live = true; // 切到別份時，晚到的回應不能蓋過來
    supa.from("contract_steps").select("*").eq("contract_id", openId).order("id").then(({ data, error: e }) => {
      if (!live) return;
      if (e) alert("❌ 簽核紀錄讀取失敗：" + e.message); else setSteps(data);
    });
    return () => { live = false; };
  }, [openId, openRev]);
  // 登記表同步卡住的原因（還沒執行登記表的 SQL 時查不到，當作沒有）
  useEffect(() => {
    setRegError("");
    if (!openId) return;
    let live = true;
    supa.from("contract_register_errors").select("message").eq("contract_id", openId).maybeSingle().then(({ data }) => { if (live) setRegError(data?.message || ""); });
    return () => { live = false; };
  }, [openId, openRev]);
  // 剛送出時編號約半分鐘內會下來：開著這頁就每 10 秒看一次
  const waiting = !!openC && !openC.contract_no && !["草稿", "作廢"].includes(openC.status);
  useEffect(() => {
    if (!waiting) return;
    const t = setInterval(async () => {
      const [{ data: c }, { data: e }] = await Promise.all([
        supa.from("contracts").select("id,contract_no,archive_no").eq("id", openId).maybeSingle(),
        supa.from("contract_register_errors").select("message").eq("contract_id", openId).maybeSingle()]);
      setRegError(e?.message || "");
      // 只補編號，其他欄位不動，正在填的簽核內容不會被清掉
      if (c?.contract_no) setDb(d => ({ ...d, contracts: d.contracts.map(x => x.id === c.id ? { ...x, contract_no: c.contract_no, archive_no: c.archive_no } : x) }));
    }, 10000);
    return () => clearInterval(t);
  }, [openId, waiting]);
  const openSlip = async (c) => {
    const w = window.open("", "_blank"); // 先開分頁，等下載完才開會被瀏覽器擋
    setBusy(true);
    try {
      const u = URL.createObjectURL(await fetchSlip(supa, c.id));
      if (w) w.location = u; else Object.assign(document.createElement("a"), { href: u, download: `合約用印單_${c.contract_no || c.id}.pdf` }).click();
      setTimeout(() => URL.revokeObjectURL(u), 600000);
    } catch (e) { w?.close(); alert("❌ " + e.message); } finally { setBusy(false); }
  };
  const go = (v) => { setText(""); setView(v); };

  const call = async (fn, args) => {
    setBusy(true);
    try {
      const { data, error: e } = await supa.rpc(fn, args);
      if (e) { alert("❌ " + e.message); await load(); return undefined; }
      await load();
      setText("");
      return data ?? true;
    } finally { setBusy(false); }
  };
  const save = async (v, send) => {
    const c = view.contract;
    setBusy(true);
    try {
      const { data: id, error: e } = await supa.rpc("contract_save", { p_id: c?.id ?? null, p_rev: c?.rev ?? null, p: v });
      if (e) { alert("❌ " + e.message); return; }
      const { data: fresh, error: e1 } = await supa.from("contracts").select("*").eq("id", id).single();
      const wrong = !e1 && fresh.dept_id !== v.dept_id; // 資料庫還是舊版時不會存部門，不能送出去
      const { error: e2 } = e1 ? { error: e1 } : wrong ? { error: { message: "部門沒有存成你選的那個，請找管理員。" } } : send ? await supa.rpc("contract_submit", { p_id: id, p_rev: fresh.rev }) : {};
      await load();
      go({ name: "detail", id });
      if (e2) alert("內容已儲存，但沒有完成：\n" + e2.message);
    } finally { setBusy(false); }
  };

  if (error) return <div style={S.card}><h3 style={S.h3}>📑 合約用印</h3><div style={{ color: "#B45309", fontSize: 14 }}>{error}</div></div>;
  if (!db) return <div style={{ color: "#888" }}>載入中⋯</div>;

  const name = (id) => db.people.find(p => p.id === id)?.name || (id === currentUser.id ? currentUser.name : `帳號 ${id}`);
  const company = (id) => db.companies.find(x => x.id === id)?.short_name || "";
  const sealName = (id) => { const s = db.seals.find(x => x.id === id); return s ? `${company(s.company_id)} ${s.kind}` : ""; };
  const dept = (id) => { const d = db.departments.find(x => x.id === id); return d ? `${d.code} ${d.name}` : ""; };

  if (view.name === "form") return <Form supa={supa} sealName={sealName} c={view.contract} companies={db.companies} seals={db.seals} departments={db.departments} myDept={db.myDept} busy={busy} onSave={save} onCancel={() => go(view.contract ? { name: "detail", id: view.contract.id } : { name: "list" })} />;

  if (view.name === "detail") {
    const c = db.contracts.find(x => x.id === view.id);
    if (!c) return <div style={S.card}><p style={S.hint}>這份合約已經不在你看得到的範圍。</p><button style={S.btn2} onClick={() => go({ name: "list" })}>回列表</button></div>;
    const mine = c.applicant_id === currentUser.id;
    const todo = db.todo.filter(x => x.contract_id === c.id);
    const stamps = todo.filter(x => x.task === "stamp");
    const args = { p_id: c.id, p_rev: c.rev };
    const rows = [["歸檔流水號", c.archive_no], ["編號", c.contract_no || (c.status === "草稿" ? "送出後取號" : c.status === "作廢" ? "沒有取號" : FILES_URL ? "取號中⋯" : "取號中（登記表還沒接上）")], ["申請人", name(c.applicant_id)], ["部門", dept(c.dept_id)], ["公司", c.company_ids.map(company).join("、")],
      ["對象", c.counterparty], ["期間", c.starts_on && `${c.starts_on} ～ ${c.ends_on || ""}`], ["類型", c.kind], ["用印方式", c.seal_mode], ["申請用章", c.seal_ids.map(sealName).join("、")], ["份數", c.copies],
      ["對方先用印", c.vendor_signed ? "是" : "否"], ["合約檔", c.file_name], ["摘要", c.summary], ["歸檔位置", c.location]];
    const stamped = steps.some(x => x.round === c.round && x.action === "用印");
    const canEdit = mine && ["草稿", "退回"].includes(c.status);
    const canVoid = (canEdit || (db.isAdm && ["簽核中", "律師審閱中", "退回", "待用印"].includes(c.status))) && !steps.some(x => x.action === "用印");
    const doStamp = (s) => confirm(`確定已經在紙本上蓋好「${sealName(s)}」？這個動作不能取消。`) && call("contract_stamp", { ...args, p_seal: s });
    return (
      <div>
        <div style={{ ...S.row, marginBottom: 12 }}><button style={S.btn2} onClick={() => go({ name: "list" })}>← 列表</button><h2 style={{ ...S.h2, margin: 0 }}>{c.title}</h2><Badge c={c} /></div>
        {todo.some(x => x.task === "sign") && <Sign key={`${c.id}-${c.rev}`} c={c} busy={busy} seen={!!file.buf && seenSha === c.file_sha256} onAct={(a, k, m) => call("contract_act", { ...args, p_action: a, p_checks: k, p_comment: m })} />}
        {stamps.length > 0 && <div style={{ ...S.card, border: "2px solid #B45309" }}>
          <h3 style={S.h3}>輪到你用印（紙本）</h3>
          {!c.contract_no && <p style={S.hint}>還沒取得合約編號，取號後才能用印。</p>}
          <div style={{ ...S.row, marginBottom: 12 }}>{stamps.map(x => <button key={x.seal_id} style={{ ...S.btn, opacity: c.contract_no ? 1 : 0.4 }} disabled={busy || !c.contract_no} onClick={() => doStamp(x.seal_id)}>已蓋好 {sealName(x.seal_id)}</button>)}</div>
          {!stamped && <div style={S.row}><input aria-label="退回原因" placeholder="退回原因" style={{ ...S.inp, width: 260 }} value={text} onChange={e => setText(e.target.value)} /><button style={{ ...S.btn2, color: "#C33", opacity: text.trim() ? 1 : 0.4 }} disabled={busy || !text.trim()} onClick={() => call("contract_act", { ...args, p_action: "退回", p_checks: {}, p_comment: text })}>退回</button></div>}
        </div>}
        {(mine || db.isAdm) && c.status === "待廠商用印" && <div style={S.card}><h3 style={S.h3}>等廠商用印</h3><button style={S.btn} disabled={busy} onClick={() => confirm("確定廠商已經用印，合約已經回來？") && call("contract_finish", { ...args, p_action: "廠商已用印", p_text: null })}>廠商已用印</button></div>}
        {todo.some(x => x.task === "archive") && <div style={S.card}><h3 style={S.h3}>歸檔</h3><div style={S.row}><input aria-label="歸檔位置" placeholder="歸檔位置" style={{ ...S.inp, width: 260 }} value={text} onChange={e => setText(e.target.value)} /><button style={{ ...S.btn, opacity: text.trim() ? 1 : 0.4 }} disabled={busy || !text.trim()} onClick={() => call("contract_finish", { ...args, p_action: "歸檔", p_text: text })}>歸檔</button></div></div>}
        {mine && c.status === "已歸檔" && <div style={S.card}><button style={S.btn} disabled={busy} onClick={() => call("contract_finish", { ...args, p_action: "簽收", p_text: null })}>簽收</button></div>}
        <div style={S.card}>
          <dl style={{ display: "grid", gridTemplateColumns: "max-content 1fr", gap: "8px 16px", margin: 0, fontSize: 14 }}>
            {rows.map(([a, b]) => b ? [<dt key={a} style={{ color: "#777" }}>{a}</dt>, <dd key={a + "v"} style={{ margin: 0, color: "#1a1a2e", whiteSpace: "pre-wrap", overflowWrap: "anywhere" }}>{b}</dd>] : null)}
          </dl>
          {regError && <p style={{ color: "#C33", fontSize: 14, margin: "12px 0 0" }}>登記表：{regError}</p>}
          {c.status !== "草稿" && FILES_URL && <div style={{ marginTop: 16 }}><button style={S.btn2} disabled={busy} onClick={() => openSlip(c)}>用印單 PDF</button></div>}
          {(canEdit || canVoid) && <div style={{ ...S.row, marginTop: 16 }}>
            {canEdit && <button style={S.btn} disabled={busy} onClick={() => go({ name: "form", contract: c })}>修改／送出</button>}
            <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} hidden={!canVoid} onClick={() => { const t = prompt("作廢原因"); if (t?.trim()) call("contract_finish", { ...args, p_action: "作廢", p_text: t }); }}>作廢</button>
          </div>}
        </div>
        {c.file_sha256 && <div style={S.card}>
          <h3 style={S.h3}>合約檔與用印位置</h3>
          {file.error && <p style={{ color: "#C33", fontSize: 14 }}>{file.error}</p>}
          {!file.error && !file.buf && <p style={S.hint}>下載中⋯</p>}
          {file.buf && <Suspense fallback="載入中⋯"><PdfMarks key={c.file_sha256} buf={file.buf} marks={c.marks} seals={db.seals.filter(x => c.seal_ids.includes(x.id))} sealName={sealName} onReady={() => setSeenSha(c.file_sha256)} /></Suspense>}
        </div>}
        <div style={S.card}>
          <h3 style={S.h3}>簽核紀錄</h3>
          {c.route.length > 0 && <p style={{ ...S.hint, marginTop: 0 }}>路線：{c.route.map(x => STEP[x]).join(" → ")} → 用印{c.vendor_signed ? "" : " → 廠商用印"} → 歸檔 → 簽收</p>}
          {!steps.length && <p style={S.hint}>還沒有紀錄</p>}
          {steps.map(x => (
            <div key={x.id} style={{ padding: "8px 0", borderBottom: "1px solid #F5F5F5", fontSize: 14, color: "#444" }}>
              <b>{STEP[x.step]}</b>　{x.action}{x.seal_id ? `（${sealName(x.seal_id)}）` : ""}　{name(x.actor_id)}{x.behalf_id ? `（代理 ${name(x.behalf_id)}）` : ""}
              {x.is_self && <span style={{ color: "#B45309", fontSize: 12 }}>　申請人本人簽核</span>}
              <div style={{ fontSize: 12, color: "#777" }}>{when(x.at)}{x.round > 1 ? `　第 ${x.round} 輪` : ""}{checksText(x.checks) && `　${checksText(x.checks)}`}</div>
              {x.comment && <div style={{ whiteSpace: "pre-wrap" }}>{x.comment}</div>}
            </div>
          ))}
        </div>
      </div>
    );
  }

  const ids = new Set(db.todo.map(x => x.contract_id));
  const lists = { todo: db.contracts.filter(c => ids.has(c.id)), mine: db.contracts.filter(c => c.applicant_id === currentUser.id), all: db.contracts };
  return (
    <div>
      <div style={{ ...S.row, justifyContent: "space-between", marginBottom: 12 }}><h2 style={{ ...S.h2, margin: 0 }}>📑 合約用印</h2><button style={S.btn} onClick={() => go({ name: "form" })}>＋ 申請用印</button></div>
      <div style={{ ...S.card, background: "#FFFBEB", fontSize: 13, color: "#92400E" }}>測試中，只有管理員看得到：{FILES_URL ? "" : "還沒接上檔案上傳與合約編號登記，"}請先不要用來送正式合約。</div>
      <div style={{ ...S.row, marginBottom: 12 }}>
        {[["todo", "待我處理"], ["mine", "我的合約"], ["all", "看得到的全部"]].map(([k, l]) => <button key={k} style={tab === k ? S.btn : S.btn2} onClick={() => setTab(k)}>{l}（{lists[k].length}）</button>)}
      </div>
      <div style={S.card}>
        {!lists[tab].length && <p style={S.hint}>目前沒有</p>}
        {lists[tab].map(c => (
          <button key={c.id} onClick={() => go({ name: "detail", id: c.id })} style={{ ...S.row, justifyContent: "space-between", width: "100%", border: "none", borderBottom: "1px solid #F5F5F5", background: "none", padding: "12px 0", cursor: "pointer", textAlign: "left", fontFamily: "inherit" }}>
            <span style={{ minWidth: 0, flex: 1 }}><b style={{ fontSize: 14, color: "#1a1a2e", overflowWrap: "anywhere" }}>{c.title}</b><span style={{ display: "block", fontSize: 12, color: "#777" }}>{[c.contract_no, dept(c.dept_id), name(c.applicant_id), c.counterparty].filter(Boolean).join("・")}</span></span>
            <Badge c={c} />
          </button>
        ))}
      </div>
    </div>
  );
}
