import { lazy, Suspense, useEffect, useState } from "react";
import DateWheel from "./DateWheel.jsx";
import { FILES_URL, fetchContract, fetchSlip, fetchStamped, fetchFinal, fetchLink, partySeals, toMarks, fromMarks, PARTY, pressSeal, imagesToPdf, uploadPdf, archiveContract, archiveName } from "./files.js";
const PdfMarks = lazy(() => import("./PdfMarks.jsx"));
import SlipView from "./SlipView.jsx";

// 合約用印（第 2A 期）：申請、簽核、紙本用印、廠商用印、歸檔、簽收。
// 規則都在資料庫函式 contract_*，這頁只負責顯示與呼叫；每次都帶 rev，別人先改過就會被擋。
const STEP = { dept_head: "部門主管", contract_finance: "財會", contract_admin: "管理部", chairman: "董事長", counterparty: "對方", seal_keeper: "用印", applicant: "申請人" };
const PRINT_NOTE = "請列印此份，並把紙本合約一起交給行政歸檔卷宗。";
const COLOR = { 草稿: "#777", 簽核中: "#1D4ED8", 律師審閱中: "#7C3AED", 退回: "#C33", 待用印: "#B45309", 待廠商用印: "#B45309", 待歸檔: "#B45309", 待紙本歸檔: "#B45309", 已歸檔: "#15803D", 已簽收: "#15803D", 作廢: "#999", 已注銷: "#999" };
export const S = {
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
const FORM = { dept_id: "", title: "", counterparty: "", starts_on: "", ends_on: "", summary: "", company_ids: [], seal_ids: [], kind: "非制式", seal_mode: "紙本", vendor_signed: false, copies: 1, is_final: true, file_name: "", file_sha256: "", marks: [], seams: [], party: null };
const Field = ({ label, children }) => <label style={{ display: "block" }}><span style={S.lbl}>{label}</span>{children}</label>;
// 永久合約：期間迄存 9999-12-31（資料庫照常檢查「期間迄要填」）
export const FOREVER = "9999-12-31";
const endText = (d) => d === FOREVER ? "永久" : (d || "");
const Check = ({ label, checked, onChange }) => <label style={{ ...S.row, gap: 6, fontSize: 14, color: "#444", cursor: "pointer" }}><input type="checkbox" checked={!!checked} onChange={e => onChange(e.target.checked)} />{label}</label>;
const Pick = ({ label, value, options, onChange }) => (
  <Field label={label}><select aria-label={label} style={S.inp} value={value || ""} onChange={e => onChange(e.target.value)}><option value="">請選</option>{options.map(o => <option key={o}>{o}</option>)}</select></Field>
);
const Badge = ({ c }) => <span style={{ color: COLOR[c.status], border: `1px solid ${COLOR[c.status]}`, borderRadius: 20, padding: "2px 10px", fontSize: 12, whiteSpace: "nowrap" }}>{c.status}{["簽核中", "退回"].includes(c.status) && c.step ? `・${STEP[c.step]}` : ""}</span>;
// 下載檔名跟 NAS 歸檔一樣：流水號-合約編號-合約名稱-對象_我方用印／雙方用印
const pdfName = (archive, no, title, who, kind) => [archive ? String(archive).padStart(3, "0") : "", no, title, who].filter(Boolean).join("-").normalize("NFC").replace(/[\\/:*?"<>|\u0000-\u001f\u007f]/g, "_").replace(/\s+/g, " ").trim().slice(0, 120) + `_${kind}.pdf`;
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

// 申請表的樣式（只影響 .cf 裡面）
const CSS = `
.cf{max-width:920px;margin:0 auto;background:#fff;border-radius:16px;border:1px solid #F0F0F0;box-shadow:0 2px 12px rgba(0,0,0,.05);color:#1a1a2e}
.cf-head{padding:26px 32px 20px;display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}
.cf-head h2{margin:0;font-size:22px;font-weight:700}.cf-head span{font-size:13px;color:#777;overflow-wrap:anywhere}
.cf section{padding:22px 32px 24px;border-top:1px solid #F1F1F4}
.cf h3{margin:0 0 14px;font-size:15px;font-weight:700;padding-left:10px;border-left:3px solid #F2A0A0;line-height:1.3}
.cf-hint{font-size:13px;color:#6b6b78;line-height:1.6;margin:0 0 12px}
.cf-note{margin:0 32px 20px;padding:10px 14px;background:#FFFBEB;color:#92400E;border-radius:10px;font-size:13px;line-height:1.6}
.cf-err{color:#C33;font-size:13px;margin-top:6px}
.cf-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px}
.cf-grid>*{grid-column:span 2;min-width:0}.cf-grid>.w4{grid-column:1/-1}.cf-grid>.w1{grid-column:span 1}
.cf-grid label>b,.cf-l{display:block;font-size:13px;font-weight:600;color:#555;margin-bottom:6px}
.cf input:not([type=radio]):not([type=checkbox]):not([type=file]),.cf textarea{width:100%;box-sizing:border-box;min-height:44px;border:1px solid #DDDDE4;border-radius:10px;padding:10px 12px;font:inherit;font-size:15px;color:inherit;background:#fff}
.cf textarea{display:block;line-height:1.6;resize:vertical}
.cf input:focus-visible,.cf textarea:focus-visible{outline:none;border-color:#E07C7C!important;box-shadow:0 0 0 3px #F2A0A040}
.cf ::placeholder{color:#8a8a96}
.cf-opts{display:flex;flex-wrap:wrap;gap:8px}
.cf-opt{position:relative;cursor:pointer}.cf-opt input{position:absolute;inset:0;opacity:0;margin:0;cursor:inherit}
.cf-opt span{display:inline-flex;align-items:center;gap:8px;min-height:42px;padding:0 16px;border:1px solid #DDDDE4;border-radius:999px;font-size:14px;color:#444;background:#fff}
.cf-opt span b{font-weight:700;letter-spacing:.5px}
.cf-opt:hover input:not(:disabled)+span{border-color:#E9A0A0}
.cf-opt input:checked+span{border-color:#D96A6A;background:#FFF1F1;color:#A63A3A;font-weight:600}
.cf-opt input:focus-visible+span{box-shadow:0 0 0 3px #F2A0A066}
.cf-opt input:disabled{cursor:not-allowed}.cf-opt input:disabled:not(:checked)+span{color:#8a8a96;background:#F7F7F9}
.cf-cos{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin:0 0 14px;align-items:start}
.cf section>.cf-l{margin-top:18px}
.cf-co{border:1px solid #DDDDE4;border-radius:14px;padding:6px 16px}.cf-co.on{border-color:#D96A6A;background:#FFFAFA;padding-bottom:16px}
.cf-check{display:flex;align-items:center;gap:10px;min-height:44px;font-size:15px;cursor:pointer}
.cf-check input{width:18px;height:18px;margin:0;accent-color:#D05E5E;flex:none}
.cf-check small{display:block;font-size:12px;color:#777;font-weight:400}.cf-co .cf-opts{padding-left:28px;margin-top:4px}
.cf-drop{position:relative;display:block;text-align:center;padding:28px 16px;border:1.5px dashed #CFCFD8;border-radius:14px;background:#FBFBFD;cursor:pointer}
.cf-drop input{position:absolute;inset:0;opacity:0;cursor:inherit;width:100%}
.cf-drop b{display:block;font-size:15px;overflow-wrap:anywhere}.cf-drop small{display:block;margin-top:6px;font-size:13px;color:#6b6b78}
.cf-drop:hover:not(.off),.cf-drop:focus-within{border-color:#E07C7C;background:#FFF7F7}.cf-drop.off{cursor:not-allowed;color:#777}
.cf footer{padding:18px 32px 26px;border-top:1px solid #F1F1F4}
.cf footer .cf-hint{margin:4px 0 0}
.cf-act{display:flex;flex-wrap:wrap;gap:10px;margin-top:14px}
.cf-act button{min-height:46px;padding:0 24px;border-radius:12px;border:1px solid #D5D5DD;background:#fff;color:#333;font:inherit;font-size:15px;font-weight:600;cursor:pointer}
.cf-act .go{background:#1a1a2e;border-color:#1a1a2e;color:#fff}.cf-act .txt{border-color:transparent;color:#666;font-weight:400}
.cf-act button:disabled{opacity:.4;cursor:not-allowed}.cf-act button:focus-visible{outline:none;box-shadow:0 0 0 3px #F2A0A088}
@media(max-width:640px){.cf-head{padding:20px 18px 16px}.cf section,.cf footer{padding-left:18px;padding-right:18px}.cf-note{margin:0 18px 16px}.cf-grid{gap:14px}.cf-grid>*,.cf-grid>.w1{grid-column:1/-1}.cf-grid>.cf-date{grid-column:span 2}.cf-cos{grid-template-columns:1fr}.cf input[type=date]{padding:10px 6px;font-size:14px}.cf-act .go{flex:1 1 100%}}
`;

const MODES = { 乙: ["只需要我方用印", "用印完成就進入歸檔，PDF 會寄給你轉給對方"], 丙: ["對方印出來蓋章後回傳", "用印完成後給對方上傳連結，對方蓋好章掃描上傳就進入歸檔"], 甲: ["對方也要用我們的電子簽名系統", "用印完成後給對方專屬連結，由對方線上蓋章或簽名"] };
const BACK = (m) => m === "甲" || m === "丙"; // 要等對方回來的模式
const emailOk = (x) => /^[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$/.test(x);
// 申請／修改表單
function Form({ supa, sealName, c, companies, seals, departments, myDept, estamp, onSave, onCancel, busy }) {
  const [v, setV] = useState(() => c ? Object.fromEntries(Object.keys(FORM).map(k => [k, c[k] ?? FORM[k]])) : { ...FORM, dept_id: departments.some(d => d.id === myDept && d.active) ? myDept : "" });
  const [reading, setReading] = useState(false);
  const set = (p) => setV(x => ({ ...x, ...p }));
  const toggle = (arr, id) => arr.includes(id) ? arr.filter(x => x !== id) : [...arr, id];
  // 取消印章時，它的框位一起拿掉
  const setSeals = (seal_ids, more = {}) => set({ ...more, seal_ids, marks: v.marks.filter(m => seal_ids.includes(m.seal_id)), seams: (more.seams || v.seams).filter(m => seal_ids.includes(m.seal_id)) });
  const setCompany = (id) => {
    const company_ids = toggle(v.company_ids, id);
    setSeals(v.seal_ids.filter(s => company_ids.includes(seals.find(x => x.id === s)?.company_id)), { company_ids });
  };
  // 騎縫章＝用大章蓋在每頁右緣；按下去會一起勾大章，兩家都有時上下錯開
  const setSeam = (id) => v.seams.some(m => m.seal_id === id) ? set({ seams: v.seams.filter(m => m.seal_id !== id) })
    : setSeals(v.seal_ids.includes(id) ? v.seal_ids : [...v.seal_ids, id], { seams: [...v.seams, { seal_id: id, y_mm: [105, 140, 70].find(y => v.seams.every(m => Math.abs(m.y_mm - y) >= 30)) ?? 175 }] });
  const [pages, setPages] = useState(0);
  const [noE, setNoE] = useState(""); // 這個檔不能電子用印的原因
  // 電子用印：管理員開放的公司與合約類型才能選
  const eOff = !estamp?.enabled ? "還沒開放" : !estamp.kinds.includes(v.kind) ? `${v.kind}合約不能用` : v.company_ids.some(id => !estamp.company_ids.includes(id)) ? "有公司還沒開放" : "";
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
      const { sha256, estamp: why } = await uploadPdf(supa, b);
      setNoE(why || "");
      // 換成不同的檔，舊的框位就不能沿用
      setV(x => ({ ...x, file_name: pdf ? fs[0].name : fs[0].name.replace(/\.[^.]+$/, "") + ".pdf", file_sha256: sha256, marks: x.file_sha256 === sha256 ? x.marks : [], party: x.party?.marks && x.file_sha256 !== sha256 ? { ...x.party, marks: [] } : x.party }));
      setPages(0); setFresh(b);
    } catch (err) { alert("❌ " + err.message); } finally { setReading(false); input.value = ""; }
  };
  const off = busy || reading || !v.title.trim() || !v.dept_id;
  const locked = !!c && (c.status !== "草稿" || c.round > 0); // 送出過就有編號，部門不能再換
  const open = companies.filter(x => x.seal_enabled);
  const marked = v.seal_ids.filter(id => !v.marks.some(m => m.seal_id === id)).map(sealName);
  const overlap = v.seams.some((a, i) => v.seams.some((b, j) => i < j && Math.abs(a.y_mm - b.y_mm) < [a, b].reduce((n, m) => n + Number(seals.find(x => x.id === m.seal_id)?.height_mm || 0), 0) / 2));
  const lack = [[v.title.trim(), "合約名稱"], [v.dept_id, "部門"], [String(v.counterparty || "").trim(), "對象"], [v.starts_on && v.ends_on, "期間"], [String(v.summary || "").trim(), "摘要"],
    [v.company_ids.length && v.company_ids.every(id => seals.some(x => x.company_id === id && v.seal_ids.includes(x.id))), "公司與印章"],
    [v.file_sha256, "合約檔"], [!v.file_sha256 || !marked.length, `用印位置（${marked.join("、")}）`], [!v.seams.length || pages !== 1, "合約只有一頁，請取消騎縫章"], [!overlap, "騎縫章重疊，請上下錯開"], [v.seal_mode !== "電子" || !eOff, `改選紙本（電子${eOff}）`], [v.seal_mode !== "電子" || !noE, noE], [v.is_final, "確認最終版本"]].filter(([ok]) => !ok).map(([, n]) => n);
  const el = v.seal_mode === "電子", pt = v.party || {}, jia = el && pt.mode === "甲", bing = el && pt.mode === "丙", setParty = (p) => set({ party: { ...pt, ...p } });
  const pKind = pt.type === "自然人" ? "簽名" : "大章";
  if (el) lack.unshift(...[[pt.mode, "對方的用印方式"], [!jia || pt.type, "對方是法人或自然人"], [!(jia || bing) || String(pt.name || "").trim(), "對方名稱"], [!(jia || bing) || !String(pt.email || "").trim() || emailOk(pt.email.trim()), "對方 Email 格式不對"], [!jia || !pt.type || !v.file_sha256 || pt.marks?.some(m => m.kind === pKind), `對方的${pKind}位置`]].filter(([ok]) => !ok).map(([, n]) => n));
  const dates = v.starts_on && v.ends_on && v.starts_on > v.ends_on;
  return (
    <div className="cf">
      <style>{CSS}</style>
      <div className="cf-head"><h2>{c ? "修改合約" : "申請用印"}</h2><span>{c ? c.title : "填好送出後，會依序送給主管與各關簽核"}</span></div>
      {c?.status === "退回" && <p className="cf-note">只改合約名稱或摘要，送出後會回到「{STEP[c.step]}」；改其他內容會從部門主管重新簽。</p>}
      <section>
        <h3>合約資料</h3>
        <div className="cf-grid">
          <label className="w2"><b>合約名稱</b><input value={v.title} onChange={e => set({ title: e.target.value })} /></label>
          <label className="w2"><b>對象</b><input value={v.counterparty} placeholder="公司或個人全名" onChange={e => set({ counterparty: e.target.value })} /></label>
          <div className="cf-date"><b className="cf-l">期間起</b><DateWheel label="期間起" value={v.starts_on} onChange={x => set({ starts_on: x })} /></div>
          {v.ends_on === FOREVER
            ? <label className="cf-date"><b>期間迄</b><input value="永久（沒有結束日期）" disabled /></label>
            : <div className="cf-date"><b className="cf-l">期間迄</b><DateWheel label="期間迄" value={v.ends_on} min={v.starts_on} onChange={x => set({ ends_on: x })} /></div>}
          <label className="cf-check w4"><input type="checkbox" checked={v.ends_on === FOREVER} onChange={e => set({ ends_on: e.target.checked ? FOREVER : "" })} /><span>永久合約，沒有結束日期</span></label>
          {dates && <div className="cf-err w4">期間迄不能早於期間起</div>}
          <label className="w4"><b>摘要</b><textarea rows={3} value={v.summary} placeholder="合作內容、金額、付款條件等重點" onChange={e => set({ summary: e.target.value })} /></label>
        </div>
      </section>
      <section>
        <h3>歸屬部門與編號</h3>
        <p className="cf-hint">{locked ? "這份合約送出過，部門與編號不能再換。" : "這份合約屬於哪個部門，就用哪個編號開頭，並送給該部門主管。"}</p>
        <div className="cf-opts" role="radiogroup" aria-label="部門">
          {departments.filter(d => d.active || d.id === v.dept_id).map(d => (
            <label key={d.id} className="cf-opt"><input type="radio" name="cf-dept" disabled={locked} checked={v.dept_id === d.id} onChange={() => set({ dept_id: d.id })} /><span><b>{d.code}</b>{d.name}</span></label>))}
        </div>
      </section>
      <section>
        <h3>用印方式</h3>
        <div className="cf-grid">
          <div className="w1"><b className="cf-l">合約類型</b><div className="cf-opts">
            {["非制式", "制式"].map(k => <label key={k} className="cf-opt"><input type="radio" name="cf-kind" checked={v.kind === k} onChange={() => set({ kind: k })} /><span>{k}</span></label>)}</div></div>
          <div className="w2"><b className="cf-l">蓋章方式</b><div className="cf-opts">
            <label className="cf-opt"><input type="radio" name="cf-mode" checked={v.seal_mode === "紙本"} onChange={() => set({ seal_mode: "紙本" })} /><span>紙本</span></label>
            <label className="cf-opt"><input type="radio" name="cf-mode" disabled={!!eOff && v.seal_mode !== "電子"} checked={v.seal_mode === "電子"} onChange={() => set({ seal_mode: "電子" })} /><span>電子{eOff ? `（${eOff}）` : ""}</span></label></div></div>
          <label className="w1"><b>份數</b><input type="number" min="1" max="99" value={v.copies} onChange={e => set({ copies: e.target.value })} /></label>
        </div>
        {el && <div style={{ marginTop: 18 }}>
          <b className="cf-l" id="cf-pm">用印完成後，對方怎麼做？</b>
          <div className="cf-cos" role="radiogroup" aria-labelledby="cf-pm">{Object.entries(MODES).map(([k, [a, b]]) => (
            <label key={k} className={pt.mode === k ? "cf-co on" : "cf-co"} style={{ cursor: "pointer", paddingBottom: 6 }}><span className="cf-check"><input type="radio" name="cf-pm" checked={pt.mode === k} onChange={() => set({ party: { ...pt, mode: k, ...(k === "丙" && !pt.name ? { name: v.counterparty } : {}) }, ...(BACK(k) ? { vendor_signed: false } : {}) })} style={{ borderRadius: "50%" }} /><span><b>{a}</b><small>{b}</small></span></span></label>))}</div>
          {jia && <>
            <b className="cf-l">對方身分</b>
            <div className="cf-opts" style={{ marginBottom: 16 }}>{[["法人", "法人（上傳印章）"], ["自然人", "自然人（手寫簽名）"]].map(([k, l]) => <label key={k} className="cf-opt"><input type="radio" name="cf-pt" checked={pt.type === k} onChange={() => setParty({ type: k, marks: pt.type === k ? pt.marks : [], name: pt.name || v.counterparty })} /><span>{l}</span></label>)}</div>
            {pt.type && <div className="cf-grid" style={{ marginBottom: 4 }}>
              <label className="w2"><b>{pt.type === "法人" ? "對方公司全名" : "對方姓名"}</b><input maxLength={100} value={pt.name || ""} onChange={e => setParty({ name: e.target.value })} /></label>
              <label className="w2"><b>對方 Email（可不填）</b><input type="email" autoComplete="off" value={pt.email || ""} onChange={e => setParty({ email: e.target.value })} /></label>
              <p className="cf-hint w4" style={{ margin: 0 }}>有填 Email，系統會直接寄簽署連結給對方；沒填也可以，用印完成後在合約頁複製連結給對方。</p>
            </div>}
          </>}
          {bing && <div className="cf-grid" style={{ marginBottom: 4 }}>
            <label className="w2"><b>對方名稱</b><input maxLength={100} value={pt.name || ""} onChange={e => setParty({ name: e.target.value })} /></label>
            <label className="w2"><b>對方 Email（可不填）</b><input type="email" autoComplete="off" value={pt.email || ""} onChange={e => setParty({ email: e.target.value })} /></label>
            <p className="cf-hint w4" style={{ margin: 0 }}>用印完成後，對方從連結下載 PDF、印出來蓋章，再掃描或拍照上傳。有填 Email 系統會直接寄連結；沒填就在合約頁複製連結給對方。</p>
          </div>}
        </div>}
        <b className="cf-l">公司與印章</b>
        <div className="cf-cos">
          {open.map(co => { const on = v.company_ids.includes(co.id); return (
            <div key={co.id} className={on ? "cf-co on" : "cf-co"}>
              <label className="cf-check"><input type="checkbox" checked={on} onChange={() => setCompany(co.id)} /><span><b>{co.short_name}</b>{co.full_name && <small>{co.full_name}</small>}</span></label>
              {on && <div className="cf-opts">{seals.filter(x => x.company_id === co.id && x.active).map(x =>
                <label key={x.id} className="cf-opt"><input type="checkbox" checked={v.seal_ids.includes(x.id)} onChange={() => setSeals(toggle(v.seal_ids, x.id))} /><span>{x.kind}</span></label>)}
                {seals.filter(x => x.company_id === co.id && x.active && x.kind === "大章" && x.height_mm > 0).map(x =>
                <label key={"seam" + x.id} className="cf-opt" title="用大章蓋在每一頁的右緣"><input type="checkbox" disabled={pages === 1 && !v.seams.some(m => m.seal_id === x.id)} checked={v.seams.some(m => m.seal_id === x.id)} onChange={() => setSeam(x.id)} /><span>騎縫章</span></label>)}</div>}
            </div>); })}
        </div>
        <label className="cf-check" hidden={jia || bing} style={jia || bing ? { display: "none" } : undefined}><input type="checkbox" checked={!!v.vendor_signed} onChange={e => set({ vendor_signed: e.target.checked })} /><span>對方已先用印</span></label>
      </section>
      <section>
        <h3>合約檔</h3>
        <label className={FILES_URL && !reading ? "cf-drop" : "cf-drop off"} onDragOver={e => e.preventDefault()} onDrop={e => { e.preventDefault(); if (FILES_URL && !reading) pickFile({ target: { files: e.dataTransfer.files, value: "" } }); }}>
          <input type="file" multiple accept="application/pdf,image/jpeg,image/png" aria-label="合約檔" disabled={reading || !FILES_URL} onChange={pickFile} />
          <b>{!FILES_URL ? "檔案上傳還沒開放" : reading ? "上傳與檢查中⋯" : v.file_name || "選擇檔案，或拖曳到這裡"}</b>
          <small>{v.file_name && FILES_URL ? "點一下可以換檔，換檔後要重新框用印位置" : "正 A4 的 PDF，或一到多張 JPG／PNG 掃描檔"}</small>
        </label>
        {!fresh && old.error && v.file_sha256 && <div className="cf-err">{old.error}</div>}
        {buf && <div style={{ marginTop: 16 }}><b className="cf-l">用印位置（每顆章至少放一個）{jia && pt.type ? `，綠色是對方的${pt.type === "法人" ? "大小章（小章可不放）" : "簽名"}` : ""}</b>
          <Suspense fallback="載入中⋯"><PdfMarks buf={buf} marks={jia && pt.type ? [...v.marks, ...toMarks(pt.marks)] : v.marks} seals={[...seals.filter(x => v.seal_ids.includes(x.id)), ...(jia && pt.type ? partySeals(pt.type) : [])]} sealName={sealName} onChange={l => set({ marks: l.filter(m => m.seal_id > 0), ...(jia ? { party: { ...pt, marks: fromMarks(l.filter(m => m.seal_id < 0)) } } : {}) })} seams={v.seams} onSeams={seams => set({ seams })} onPages={setPages} /></Suspense></div>}
      </section>
      <footer>
        <label className="cf-check"><input type="checkbox" checked={!!v.is_final} onChange={e => set({ is_final: e.target.checked })} /><span>用印合約為最終版本</span></label>
        {lack.length > 0 && <div className="cf-hint" aria-live="polite">送出前還缺：{lack.join("、")}</div>}
        <div className="cf-act">
          <button className="go" disabled={off || lack.length > 0 || dates} onClick={() => onSave(v, true)}>送出簽核</button>
          <button disabled={off || dates} onClick={() => onSave(v, false)}>存草稿</button>
          <button className="txt" disabled={busy} onClick={onCancel}>取消</button>
        </div>
      </footer>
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
        {c.step === "contract_admin" && <><Check label={`確認合約期間：${c.starts_on} ～ ${endText(c.ends_on)}`} checked={k.period_ok} onChange={x => set({ period_ok: x })} />{odd && viol}</>}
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

// 電子用印：看過合約檔、重新輸入密碼才能按
function Press({ stamps, sealName, busy, ready, onPress }) {
  const [pw, setPw] = useState("");
  const [seal, setSeal] = useState(stamps[0].seal_id);
  return (
    <form style={{ marginBottom: 12 }} onSubmit={async e => { e.preventDefault(); if (!ready || !pw || busy) return; const p = pw; setPw(""); await onPress(seal, p); }}>
      <p style={{ ...S.hint, marginTop: 0 }}>按下去就會蓋上真正的印章，<b>不能取消</b>。請先看過下面的合約檔與用印位置，再輸入你的登入密碼。</p>
      <div style={{ ...S.row, marginBottom: 10 }}>{stamps.map(x => <label key={x.seal_id} style={{ ...S.row, gap: 6, fontSize: 14, cursor: "pointer" }}><input type="radio" name="press-seal" checked={seal === x.seal_id} onChange={() => setSeal(x.seal_id)} />{sealName(x.seal_id)}</label>)}</div>
      <div style={S.row}>
        <input type="password" autoComplete="off" aria-label="登入密碼" placeholder="登入密碼" style={{ ...S.inp, width: 200 }} value={pw} onChange={e => setPw(e.target.value)} />
        <button style={{ ...S.btn, background: "#B91C1C", opacity: ready && pw ? 1 : 0.4 }} disabled={busy || !ready || !pw}>用印：{sealName(seal)}</button>
        {!ready && <span style={S.hint}>取得編號、合約檔打開後才能用印</span>}
      </div>
    </form>
  );
}

const mailText = (m, who) => !m ? "" : m.sent_at ? `${who}已在 ${when(m.sent_at)} 寄出。` : m.skipped ? "" : m.error ? `${who}沒寄成功（${m.error}）。` : `${who}排隊中，還沒寄出。`;
// 甲：對方的簽署連結與進度
// 歸檔：mini 把檔案照命名規則存進 NAS 的「部門合約」資料夾；紙本（或對方改紙本）要上傳蓋好章的掃描檔
function Archive({ supa, c, scan, mine, onDone, onPrint }) {
  const [file, setFile] = useState(null), [busy, setBusy] = useState(false), [nas, setNas] = useState(false);
  const ready = c.contract_no && c.archive_no;
  const pick = async (e) => {
    const input = e.target, fs = [...(input.files || [])];
    if (!fs.length) return;
    const pdf = fs.every(f => f.type === "application/pdf"), img = fs.every(f => ["image/jpeg", "image/png"].includes(f.type));
    if (!(pdf && fs.length === 1) && !img) { alert("請選一個 PDF，或一到多張 JPG／PNG（依選取順序成頁）"); input.value = ""; return; }
    setBusy(true);
    try { setFile({ buf: pdf ? await fs[0].arrayBuffer() : await imagesToPdf(fs), name: pdf ? fs[0].name : `${fs.length} 張圖片` }); }
    catch (err) { alert("❌ " + err.message); input.value = ""; } finally { setBusy(false); }
  };
  const both = scan && c.seal_mode !== "紙本"; // 電子用印：對方蓋好後回來的檔案
  const go = async () => {
    if (both && c.status === "待廠商用印" && !confirm("確定這是雙方都用印好的檔案？上傳後就會歸檔，給對方的連結會作廢。")) return;
    setBusy(true);
    try {
      const r = await archiveContract(supa, c.id, scan ? file.buf : null);
      await onDone();
      // 紙本：跳出用印單請他列印，和紙本合約一起交給行政歸檔卷宗
      if (c.seal_mode === "紙本") onPrint?.(); else alert(`✅ 已歸檔到 NAS\n${r.name}`);
    }
    catch (err) { if (err.message === "NAS_OFFLINE") setNas(true); else alert("❌ " + err.message); }
    finally { setBusy(false); }
  };
  return (
    <div style={S.card}>
      <h3 style={S.h3}>{both ? "上傳雙方用印的檔案" : mine && c.seal_mode === "紙本" ? "上傳收回的合約" : "歸檔"}</h3>
      <p style={{ ...S.hint, marginTop: 0 }}>{c.seal_mode === "紙本" ? `${c.status === "待廠商用印" ? "需要對方用印的，請等對方蓋好收回後再上傳。" : ""}請上傳蓋好章的合約掃描檔（PDF，或一到多張 JPG／PNG），系統會在第一頁加上用印單當封面。` : scan ? `${c.status === "待廠商用印" ? "對方如果用 Email、LINE 或紙本把合約給你，不用等對方按連結，直接在這裡上傳。" : ""}請上傳雙方都蓋好章的檔案（PDF，或一到多張 JPG／PNG），系統會在第一頁加上用印單當封面。` : "會把用印完成的合約檔存進 NAS。"}按「{both ? "上傳並歸檔" : "歸檔"}」後，系統會把檔案存到 NAS「{c.contract_no?.slice(0, 2) || ""}合約」資料夾，歸檔位置自動填好。</p>
      {c.seal_mode === "紙本" && <p style={S.hint}>按「歸檔」後會跳出用印單，請列印出來，和紙本合約一起交給行政歸檔卷宗；行政收到後填好鐵櫃位置才算完成。</p>}
      {ready ? <p style={{ ...S.hint, overflowWrap: "anywhere" }}>檔名：{archiveName(c)}</p> : <p style={{ ...S.hint, color: "#C33" }}>還沒取到合約編號和歸檔流水號，取到後才能歸檔。</p>}
      {scan && <div style={{ marginBottom: 12 }}><input type="file" accept="application/pdf,image/jpeg,image/png" multiple disabled={busy} onChange={pick} aria-label="上傳掃描檔" />{file && <span style={{ ...S.hint, marginLeft: 8 }}>已選：{file.name}</span>}</div>}
      <button style={{ ...S.btn, opacity: ready && (!scan || file) ? 1 : 0.4 }} disabled={busy || !ready || (scan && !file)} onClick={go}>{busy ? "處理中⋯" : both ? "上傳並歸檔" : "歸檔"}</button>
      {nas && <div role="dialog" aria-modal="true" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 400, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 16, padding: 24, maxWidth: 380, width: "100%", textAlign: "center" }}>
          <div style={{ fontSize: 30, marginBottom: 8 }}>🔌</div>
          <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 8 }}>NAS 沒有連上</div>
          <p style={{ fontSize: 14, color: "#555", lineHeight: 1.7, margin: "0 0 18px" }}>這次沒有歸檔。請聯絡阿寧把 NAS 連上，連好之後再按一次「{both ? "上傳並歸檔" : "歸檔"}」。</p>
          <button style={S.btn} onClick={() => setNas(false)}>知道了</button>
        </div>
      </div>}
    </div>
  );
}

// 紙本歸檔：行政收到紙本合約和用印單後，填放在哪個鐵櫃才結案
function PaperFile({ busy, onFile }) {
  const [loc, setLoc] = useState("");
  return (
    <div style={{ ...S.card, border: "2px solid #B45309" }}>
      <h3 style={S.h3}>紙本歸檔：填鐵櫃位置</h3>
      <p style={{ ...S.hint, marginTop: 0 }}>掃描檔已經存進 NAS。收到申請人交來的紙本合約和用印單後，放進卷宗，填好放在哪個鐵櫃，這份合約就完成歸檔，系統會寄【已歸檔】信給申請人。</p>
      <div style={S.row}>
        <input aria-label="鐵櫃位置" placeholder="例如：A 櫃第 3 層／HR 卷宗" maxLength={100} style={{ ...S.inp, width: 280 }} value={loc} onChange={e => setLoc(e.target.value)} />
        <button style={{ ...S.btn, opacity: loc.trim() ? 1 : 0.4 }} disabled={busy || !loc.trim()} onClick={() => onFile(loc.trim())}>已收到紙本，完成歸檔</button>
      </div>
    </div>
  );
}

function Party({ supa, c, party, mails, owner, busy, onFinal, onRenew }) {
  const [url, setUrl] = useState(""), [note, setNote] = useState(""), [email, setEmail] = useState(null);
  useEffect(() => { setUrl(""); setNote(""); setEmail(null); }, [c.id, c.rev]);
  if (!party) return null;
  const old = party.status === "等待" && new Date(party.expires_at) <= new Date(), wait = party.status === "等待" && !old, up = c.party.mode === "丙";
  const copy = async () => {
    try {
      const x = url || (await fetchLink(supa, c.id)).url; setUrl(x);
      try { await navigator.clipboard.writeText(x); setNote("已複製，可以貼給對方了"); } catch { setNote("請長按下面的連結複製"); }
    } catch (e) { setNote("❌ " + e.message); }
  };
  const link = mails.find(m => m.kind === "link"), mine = mails.find(m => m.kind === "link_own"), done = mails.find(m => m.kind === "done");
  const addr = (email ?? party.email ?? "").trim(), bad = addr && !emailOk(addr);
  return (
    <div style={{ ...S.card, border: `2px solid ${party.status === "已簽" ? "#15803D" : party.status === "拒簽" || old ? "#C33" : "#B45309"}` }}>
      <h3 style={S.h3}>{party.status === "已簽" ? "雙方用印完成" : party.status === "拒簽" ? "對方拒簽" : party.status === "已取消" ? "對方改用紙本，連結已作廢" : old ? (up ? "上傳連結已過期" : "簽署連結已過期") : up ? "等對方蓋章後上傳回簽檔" : `等對方${c.party.type === "法人" ? "上傳印章" : "手寫簽名"}`}</h3>
      {party.status === "已簽" && <><p style={{ ...S.hint, marginTop: 0 }}>{party.signer?.name}{party.signer?.title ? `（${party.signer.title}）` : ""} 在 {when(party.signed_at)} {up ? "上傳了回簽檔，歸檔時會用這份。" : "完成。"}{up ? "" : done ? mailText(done, `寄給 ${done.to_email} 的完成檔`) : "申請時沒有填對方 Email，請把完成檔轉寄給對方。"}</p><button style={S.btn} disabled={busy} onClick={onFinal}>{up ? "下載對方回傳的合約" : "下載雙方用印完成的合約"}</button></>}
      {party.status === "拒簽" && <p style={{ ...S.hint, marginTop: 0, whiteSpace: "pre-wrap", color: "#C33" }}>{party.signer?.name}：{party.reason}</p>}
      {wait && <p style={{ ...S.hint, marginTop: 0 }}>連結到 {when(party.expires_at)} 有效，{up ? "對方上傳一次就完成" : "只能簽一次"}。{party.viewed_at ? `對方在 ${when(party.viewed_at)} 打開過。` : "對方還沒打開。"}{link ? mailText(link, `寄給 ${link.to_email} 的連結`) : "沒有填對方 Email，請複製連結給對方。"}{mailText(mine, "寄給申請人的連結")}</p>}
      {owner && wait && <><div style={S.row}><button style={S.btn} disabled={busy} onClick={copy}>{up ? "複製上傳連結" : "複製簽署連結"}</button>{note && <span style={S.hint} role="status">{note}</span>}</div>
        {url && <input readOnly aria-label={up ? "上傳連結" : "簽署連結"} style={{ ...S.inp, marginTop: 10, fontSize: 12 }} value={url} onFocus={e => e.target.select()} />}</>}
      {owner && ["等待", "拒簽"].includes(party.status) && <div style={{ marginTop: 14 }}>
        {email === null ? <button style={S.btn2} disabled={busy} onClick={() => setEmail(party.email || "")}>重新產生連結／改對方 Email</button> : <>
          <label style={{ display: "block", maxWidth: 360, marginBottom: 8 }}><span style={S.lbl}>對方 Email（可不填）</span><input type="email" autoComplete="off" style={S.inp} value={email} onChange={e => setEmail(e.target.value)} /></label>
          <p style={{ ...S.hint, margin: "0 0 8px" }}>舊連結會立刻失效，期限重新算 14 天{addr ? "，並寄新連結給對方" : ""}。</p>
          <div style={S.row}><button style={{ ...S.btn, opacity: bad ? 0.4 : 1 }} disabled={busy || bad} onClick={() => onRenew(addr || null)}>產生新連結</button><button style={S.btn2} onClick={() => setEmail(null)}>取消</button></div></>}
      </div>}
    </div>
  );
}

export default function Contracts({ supa, currentUser }) {
  const [db, setDb] = useState(null);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  // 信裡的連結 ?c=編號：直接打開那份合約，用過就從網址拿掉（重新整理不會一直跳回來）
  const [view, setView] = useState(() => { const id = new URLSearchParams(window.location.search).get("c"); return /^\d+$/.test(id || "") ? { name: "detail", id: Number(id) } : { name: "list" }; }); // list／form／detail
  useEffect(() => { const q = new URLSearchParams(window.location.search); if (q.has("c")) { q.delete("c"); window.history.replaceState(null, "", window.location.pathname + (q.toString() ? "?" + q : "") + window.location.hash); } }, []);
  const [tab, setTab] = useState("todo");
  const [text, setText] = useState("");

  const load = async () => {
    const res = await Promise.all([
      supa.from("contracts").select("*").order("id", { ascending: false }).limit(1000),
      supa.from("companies").select("*").order("sort"), supa.from("seals").select("*").order("id"),
      supa.from("departments").select("*").order("sort"), supa.rpc("contract_todo"), supa.rpc("contract_people"), supa.rpc("has_duty", { p_duty: "contract_admin" }),
      supa.from("user_departments").select("dept_id").eq("user_id", currentUser.id),
    ]);
    const { data: estamp } = await supa.from("contract_estamp_settings").select("*").maybeSingle(); // 還沒執行電子用印的 SQL 時是空的＝沒開放
    const bad = res.find(r => r.error);
    if (bad) {
      setError(["42P01", "PGRST202", "PGRST205"].includes(bad.error.code) ? "資料庫還沒執行第 2A 期 SQL（20261201000000_contract_phase2a.sql），執行後重新整理即可。" : "讀取失敗：" + bad.error.message);
      return null;
    }
    const [contracts, companies, seals, departments, todo, people, isAdm, mine] = res.map(r => r.data);
    setError("");
    setDb({ estamp, contracts, companies, seals, departments, todo, people, isAdm: isAdm === true, myDept: mine[0]?.dept_id });
    return contracts;
  };
  useEffect(() => { load(); }, []);

  const [steps, setSteps] = useState([]);
  const openId = view.name === "detail" ? view.id : null;
  const openC = db?.contracts.find(x => x.id === openId);
  const file = useContractFile(supa, openC);
  const [seenSha, setSeenSha] = useState("");
  const [regError, setRegError] = useState("");
  const [estamp, setEstamp] = useState(null);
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
  // 電子用印的進度；按過用印還沒套印好就每 5 秒看一次
  const eWait = openC?.seal_mode === "電子" && openC.status === "待用印";
  useEffect(() => {
    setEstamp(null);
    if (!openId || openC?.seal_mode !== "電子") return;
    let live = true;
    const look = async () => {
      const { data } = await supa.from("contract_estamps").select("sha256,asked_at,done_at,error").eq("contract_id", openId).maybeSingle();
      if (!live) return;
      setEstamp(data || null);
      if (eWait && data?.sha256) load();
    };
    look();
    const t = eWait ? setInterval(look, 5000) : null;
    return () => { live = false; clearInterval(t); };
  }, [openId, openRev, eWait]);
  // 對方簽署與寄信的進度；等對方時每 15 秒看一次
  const [party, setParty] = useState(null), [mails, setMails] = useState([]);
  const pWait = BACK(openC?.party?.mode) && openC.status === "待廠商用印";
  useEffect(() => {
    setParty(null); setMails([]);
    if (!openId || !openC?.party) return;
    let live = true;
    const look = async () => {
      const [a, b, n] = await Promise.all([supa.from("contract_parties").select("status,email,expires_at,viewed_at,signed_at,signer,reason,sha256").eq("contract_id", openId).maybeSingle(),
        supa.from("contract_mails").select("id,kind,to_email,created_at,sent_at,error,skipped").eq("contract_id", openId).order("id", { ascending: false }), supa.from("contracts").select("rev").eq("id", openId).maybeSingle()]);
      if (!live) return;
      setParty(a.data || null); setMails(b.data || []);
      if (n.data && n.data.rev !== openRev) load();
    };
    look();
    const t = pWait ? setInterval(look, 15000) : null;
    return () => { live = false; clearInterval(t); };
  }, [openId, openRev, pWait]);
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
  const [slip, setSlip] = useState(null);
  const openSlip = async (c, note) => {
    setBusy(true);
    try { setSlip({ blob: await fetchSlip(supa, c.id), name: `合約用印單_${c.contract_no || c.id}.pdf`, note }); }
    catch (e) { alert("❌ " + e.message); } finally { setBusy(false); }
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
      const { error: e2 } = e1 ? { error: e1 } : wrong ? { error: { message: "部門沒有存成你選的那個，請找管理員。" } } : !e1 && v.seal_mode === "電子" && v.party && !fresh.party ? { error: { message: "對方的用印方式沒有存進去，請找管理員。" } } : (fresh.seams || []).length !== v.seams.length ? { error: { message: "騎縫章沒有存進去，請找管理員。" } } : send ? await supa.rpc("contract_submit", { p_id: id, p_rev: fresh.rev }) : {};
      await load();
      go({ name: "detail", id });
      if (e2) alert("內容已儲存，但沒有完成：\n" + e2.message);
    } finally { setBusy(false); }
  };

  if (error) return <div style={S.card}><h3 style={S.h3}>📑 合約用印</h3><div style={{ color: "#B45309", fontSize: 14 }}>{error}</div></div>;
  if (!db) return <div style={{ color: "#888" }}>載入中⋯</div>;

  const name = (id) => db.people.find(p => p.id === id)?.name || (id === currentUser.id ? currentUser.name : `帳號 ${id}`);
  const company = (id) => db.companies.find(x => x.id === id)?.short_name || "";
  const sealName = (id) => { if (id < 0) return `對方 ${PARTY[id].kind}`; const s = db.seals.find(x => x.id === id); return s ? `${company(s.company_id)} ${s.kind}` : ""; };
  const dept = (id) => { const d = db.departments.find(x => x.id === id); return d ? `${d.code} ${d.name}` : ""; };

  if (view.name === "form") return <Form supa={supa} sealName={sealName} c={view.contract} companies={db.companies} seals={db.seals} departments={db.departments} estamp={db.estamp} myDept={db.myDept} busy={busy} onSave={save} onCancel={() => go(view.contract ? { name: "detail", id: view.contract.id } : { name: "list" })} />;

  if (view.name === "detail") {
    const c = db.contracts.find(x => x.id === view.id);
    if (!c) return <div style={S.card}><p style={S.hint}>這份合約已經不在你看得到的範圍。</p><button style={S.btn2} onClick={() => go({ name: "list" })}>回列表</button></div>;
    const mine = c.applicant_id === currentUser.id;
    const todo = db.todo.filter(x => x.contract_id === c.id);
    const stamps = todo.filter(x => x.task === "stamp");
    const args = { p_id: c.id, p_rev: c.rev };
    const rows = [["歸檔流水號", c.archive_no], ["編號", c.contract_no || (c.status === "草稿" ? "送出後取號" : c.status === "作廢" ? "沒有取號" : FILES_URL ? "取號中⋯" : "取號中（登記表還沒接上）")], ["申請人", name(c.applicant_id)], ["部門", dept(c.dept_id)], ["公司", c.company_ids.map(company).join("、")],
      ["對象", c.counterparty], ["期間", c.starts_on && `${c.starts_on} ～ ${endText(c.ends_on)}`], ["類型", c.kind], ["用印方式", c.seal_mode], ["對方用印", c.party?.mode === "甲" ? `對方電子用印（${c.party.type}）` : c.party?.mode === "丙" ? "對方印出來蓋章後回傳" : c.party?.mode === "乙" ? "只需要我方用印" : ""], ["對方名稱", c.party?.name], ["申請用章", c.seal_ids.map(sealName).join("、")], ["騎縫章", (c.seams || []).map(m => company(db.seals.find(x => x.id === m.seal_id)?.company_id)).join("、")], ["份數", c.copies],
      ["對方先用印", c.vendor_signed ? "是" : "否"], ["合約檔", c.file_name], ["摘要", c.summary], ["歸檔位置", c.location], ["鐵櫃位置", c.paper_location]];
    const stamped = steps.some(x => x.round === c.round && x.action === "用印");
    const canEdit = mine && ["草稿", "退回"].includes(c.status);
    // 撤回：申請人送出後、還沒蓋任何章前，自己拉回來改（回到「退回」狀態）
    const canWithdraw = mine && ["簽核中", "律師審閱中", "待用印"].includes(c.status) && !stamped;
    // 注銷：蓋過章但不要了（還沒蓋章用作廢；已歸檔不能注銷）
    const canRevoke = (mine || db.isAdm) && (["待廠商用印", "待歸檔"].includes(c.status) || (c.status === "待用印" && steps.some(x => x.action === "用印")));
    const revoked = c.status === "已注銷" && [...steps].reverse().find(x => x.action === "注銷");
    const canVoid = (canEdit || (db.isAdm && ["簽核中", "律師審閱中", "退回", "待用印"].includes(c.status))) && !steps.some(x => x.action === "用印");
    const openStamped = async () => {
      const w = window.open("", "_blank");
      setBusy(true);
      try { const u = URL.createObjectURL(await fetchStamped(supa, c.id, estamp.sha256)); if (w) w.location = u; else Object.assign(document.createElement("a"), { href: u, download: pdfName(c.archive_no, c.contract_no, c.title, c.counterparty, c.vendor_signed ? "雙方用印" : "我方用印") }).click(); setTimeout(() => URL.revokeObjectURL(u), 600000); }
      catch (e) { w?.close(); alert("❌ " + e.message); } finally { setBusy(false); }
    };
    const openFinal = async () => {
      setBusy(true);
      try { const u = URL.createObjectURL(await fetchFinal(supa, c.id, party.sha256)), a = Object.assign(document.createElement("a"), { href: u, download: pdfName(c.archive_no, c.contract_no, c.title, c.counterparty, "雙方用印") }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 600000); }
      catch (e) { alert("❌ " + e.message); } finally { setBusy(false); }
    };
    const press = async (seal, pw) => {
      setBusy(true);
      try { await pressSeal(supa, c, seal, pw); await load(); return true; }
      catch (e) { alert("❌ " + e.message); await load(); return false; } finally { setBusy(false); }
    };
    const doStamp = (s) => confirm(`確定已經在紙本上蓋好「${sealName(s)}」？這個動作不能取消。`) && call("contract_stamp", { ...args, p_seal: s });
    return (
      <div>
        <div style={{ ...S.row, marginBottom: 12 }}><button style={S.btn2} onClick={() => go({ name: "list" })}>← 列表</button><h2 style={{ ...S.h2, margin: 0 }}>{c.title}</h2><Badge c={c} /></div>
        {todo.some(x => x.task === "sign") && <Sign key={`${c.id}-${c.rev}`} c={c} busy={busy} seen={!!file.buf && seenSha === c.file_sha256} onAct={(a, k, m) => call("contract_act", { ...args, p_action: a, p_checks: k, p_comment: m })} />}
        {stamps.length > 0 && <div style={{ ...S.card, border: "2px solid #B45309" }}>
          <h3 style={S.h3}>輪到你用印（{c.seal_mode}）</h3>
          {!c.contract_no && <p style={S.hint}>還沒取得合約編號，取號後才能用印。</p>}
          {c.seal_mode === "紙本" && stamps.some(x => c.seams?.some(m => m.seal_id === x.seal_id)) && <p style={{ ...S.hint, color: "#B45309", fontWeight: 600 }}>這份要蓋騎縫章：把每一份合約攤開，用大章蓋在右緣，每一頁都要蓋到。高度看下面合約檔右邊的虛線。</p>}
          {c.seal_mode === "電子" ? <Press key={c.rev} stamps={stamps} sealName={sealName} busy={busy} ready={!!c.contract_no && !!file.buf && seenSha === c.file_sha256} onPress={press} /> :
          <div style={{ ...S.row, marginBottom: 12 }}>{stamps.map(x => <button key={x.seal_id} style={{ ...S.btn, opacity: c.contract_no ? 1 : 0.4 }} disabled={busy || !c.contract_no} onClick={() => doStamp(x.seal_id)}>已蓋好 {sealName(x.seal_id)}</button>)}</div>}
          {!stamped && <div style={S.row}><input aria-label="退回原因" placeholder="退回原因" style={{ ...S.inp, width: 260 }} value={text} onChange={e => setText(e.target.value)} /><button style={{ ...S.btn2, color: "#C33", opacity: text.trim() ? 1 : 0.4 }} disabled={busy || !text.trim()} onClick={() => call("contract_act", { ...args, p_action: "退回", p_checks: {}, p_comment: text })}>退回</button></div>}
        </div>}
        {eWait && estamp && !estamp.sha256 && <div style={{ ...S.card, color: estamp.error ? "#C33" : "#1D4ED8" }} aria-live="polite">{estamp.error ? `套印還沒成功，系統會一直重試：${estamp.error}` : "每顆章都按過了，正在套印⋯"}</div>}
        {revoked && <div style={{ ...S.card, border: "2px solid #999" }}><h3 style={{ ...S.h3, color: "#666" }}>這份合約已注銷</h3><p style={{ ...S.hint, margin: 0, whiteSpace: "pre-wrap" }}>{name(revoked.actor_id)} 在 {when(revoked.at)} 注銷。原因：{revoked.comment}</p></div>}
        {estamp?.sha256 && <div style={{ ...S.card, border: "2px solid #15803D" }}><h3 style={S.h3}>電子用印完成</h3><p style={{ ...S.hint, marginTop: 0 }}>這份已鎖定。最後一頁是查驗頁，對方掃碼可以核對檔案有沒有被改過；用印單是內部資料，不會附在裡面。</p><button style={S.btn} disabled={busy} onClick={openStamped}>{BACK(c.party?.mode) ? "下載我方用印的合約" : "下載用印完成的合約"}</button>
          {c.party?.mode === "乙" && <p style={{ ...S.hint, margin: "10px 0 0" }}>只需要我方用印：請把這份檔案轉寄給對方。{mailText(mails.find(m => m.kind === "pdf"), "系統寄給申請人的信")}</p>}</div>}
        {BACK(c.party?.mode) && estamp?.sha256 && <Party supa={supa} c={c} party={party} mails={mails} owner={mine || db.isAdm || currentUser.role === "admin"} busy={busy} onFinal={openFinal} onRenew={email => call("contract_party_renew", { ...args, p_email: email })} />}
        {(mine || db.isAdm) && c.status === "待廠商用印" && !BACK(c.party?.mode) && !(c.seal_mode === "紙本" && todo.some(x => x.task === "archive")) && <div style={S.card}><h3 style={S.h3}>等廠商用印</h3><button style={S.btn} disabled={busy} onClick={() => confirm("確定廠商已經用印，合約已經回來？") && call("contract_finish", { ...args, p_action: "廠商已用印", p_text: null })}>廠商已用印</button></div>}
        {(todo.some(x => x.task === "archive") || (db.isAdm && c.status === "待歸檔") || ((mine || db.isAdm) && c.status === "待廠商用印" && BACK(c.party?.mode))) && <Archive supa={supa} c={c} mine={mine} scan={c.seal_mode !== "電子" || (BACK(c.party?.mode) && party?.status !== "已簽")} onDone={load} onPrint={() => openSlip(c, PRINT_NOTE)} />}
        {(todo.some(x => x.task === "paper") || (db.isAdm && c.status === "待紙本歸檔")) && <PaperFile busy={busy} onFile={loc => call("contract_finish", { ...args, p_action: "紙本歸檔", p_text: loc })} />}
        {mine && c.status === "待紙本歸檔" && !todo.some(x => x.task === "paper") && <div style={S.card}><h3 style={S.h3}>等行政收紙本歸檔</h3><p style={{ ...S.hint, marginTop: 0 }}>{PRINT_NOTE}</p><button style={S.btn2} disabled={busy} onClick={() => openSlip(c, PRINT_NOTE)}>列印用印單</button></div>}
        {mine && c.status === "已歸檔" && <div style={S.card}><button style={S.btn} disabled={busy} onClick={() => call("contract_finish", { ...args, p_action: "簽收", p_text: null })}>簽收</button></div>}
        <div style={S.card}>
          <dl style={{ display: "grid", gridTemplateColumns: "max-content 1fr", gap: "8px 16px", margin: 0, fontSize: 14 }}>
            {rows.map(([a, b]) => b ? [<dt key={a} style={{ color: "#777" }}>{a}</dt>, <dd key={a + "v"} style={{ margin: 0, color: "#1a1a2e", whiteSpace: "pre-wrap", overflowWrap: "anywhere" }}>{b}</dd>] : null)}
          </dl>
          {regError && <p style={{ color: "#C33", fontSize: 14, margin: "12px 0 0" }}>登記表：{regError}</p>}
          {c.status !== "草稿" && FILES_URL && <div style={{ marginTop: 16 }}><button style={S.btn2} disabled={busy} onClick={() => openSlip(c)}>用印單 PDF</button></div>}
          {slip && <SlipView {...slip} onClose={() => setSlip(null)} />}
          {canRevoke && <div style={{ marginTop: 16, paddingTop: 14, borderTop: "1px solid #F0F0F0" }}>
            <button style={{ ...S.btn2, color: "#C33", borderColor: "#E8B4B4" }} disabled={busy} onClick={() => { if (!confirm("注銷後這份合約就不會歸檔，對方的連結也會失效，不能復原。確定要注銷？")) return; const t = prompt("注銷原因（例如：測試、內容簽錯、對方取消合作）"); if (t?.trim()) call("contract_finish", { ...args, p_action: "注銷", p_text: t }); }}>注銷合約</button>
            <p style={{ ...S.hint, margin: "6px 0 0" }}>已經蓋章但不要了（測試、簽錯、對方取消）才用。合約編號和流水號會保留，登記表標「已注銷」。</p>
          </div>}
          {(canEdit || canVoid || canWithdraw) && <div style={{ ...S.row, marginTop: 16 }}>
            {canEdit && <button style={S.btn} disabled={busy} onClick={() => go({ name: "form", contract: c })}>修改／送出</button>}
            {canWithdraw && <button style={S.btn2} disabled={busy} onClick={() => confirm("撤回後簽核會停下來，合約回到你這裡修改，改完要重新送出。確定撤回？") && call("contract_withdraw", { ...args, p_text: null })}>撤回修改</button>}
            <button style={{ ...S.btn2, color: "#C33" }} disabled={busy} hidden={!canVoid} onClick={() => { const t = prompt("作廢原因"); if (t?.trim()) call("contract_finish", { ...args, p_action: "作廢", p_text: t }); }}>作廢</button>
          </div>}
        </div>
        {c.file_sha256 && <div style={S.card}>
          <h3 style={S.h3}>合約檔與用印位置</h3>
          {file.error && <p style={{ color: "#C33", fontSize: 14 }}>{file.error}</p>}
          {!file.error && !file.buf && <p style={S.hint}>下載中⋯</p>}
          {file.buf && <Suspense fallback="載入中⋯"><PdfMarks key={c.file_sha256} buf={file.buf} marks={[...c.marks, ...toMarks(c.party?.marks)]} seams={c.seams} seals={[...db.seals.filter(x => c.seal_ids.includes(x.id)), ...(c.party?.mode === "甲" ? partySeals(c.party.type) : [])]} sealName={sealName} onReady={() => setSeenSha(c.file_sha256)} /></Suspense>}
        </div>}
        <div style={S.card}>
          <h3 style={S.h3}>簽核紀錄</h3>
          {c.route.length > 0 && <p style={{ ...S.hint, marginTop: 0 }}>路線：{c.route.map(x => STEP[x]).join(" → ")} → 用印{c.vendor_signed || c.party?.mode === "乙" ? "" : c.party?.mode === "甲" ? " → 對方電子用印" : c.party?.mode === "丙" ? " → 對方上傳回簽檔" : " → 廠商用印"} → 歸檔 → 簽收</p>}
          {!steps.length && <p style={S.hint}>還沒有紀錄</p>}
          {steps.map(x => (
            <div key={x.id} style={{ padding: "8px 0", borderBottom: "1px solid #F5F5F5", fontSize: 14, color: "#444" }}>
              <b>{STEP[x.step]}</b>　{x.step === "counterparty" ? x.comment : x.action}{x.seal_id ? `（${sealName(x.seal_id)}）` : ""}{x.step === "counterparty" ? "" : `　${name(x.actor_id)}`}{x.behalf_id ? `（代理 ${name(x.behalf_id)}）` : ""}
              {x.is_self && <span style={{ color: "#B45309", fontSize: 12 }}>　申請人本人簽核</span>}
              <div style={{ fontSize: 12, color: "#777" }}>{when(x.at)}{x.round > 1 ? `　第 ${x.round} 輪` : ""}{checksText(x.checks) && `　${checksText(x.checks)}`}</div>
              {x.comment && x.step !== "counterparty" && <div style={{ whiteSpace: "pre-wrap" }}>{x.comment}</div>}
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
      {!FILES_URL && <div style={{ ...S.card, background: "#FFFBEB", fontSize: 13, color: "#92400E" }}>還沒接上檔案上傳與合約編號登記，請先不要用來送正式合約。</div>}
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
