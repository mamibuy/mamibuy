// 歸檔公文函：管理部領號（DOC＋日期＋3 碼）→ 上傳掃描檔 → mini 存進 NAS「公文函&其他」並寫登記表「公文函」分頁
import { useEffect, useState } from "react";
import { S } from "./Contracts.jsx";
import { archiveDoc, imagesToPdf } from "./files.js";

const COLOR = { 已領號: "#B45309", 已歸檔: "#15803D", 作廢: "#999" };
const fileName = (d) => [d.archive_no, d.doc_no, d.subject, d.issuer].join("-").normalize("NFC").replace(/[\u0000-\u001f\u007f‪-‮⁦-⁩]/g, "").replace(/[\\/:*?"<>|]/g, "_").replace(/\s+/g, " ").trim() + ".pdf";

function NasDown({ onClose }) {
  return (
    <div role="dialog" aria-modal="true" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 400, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: "#fff", borderRadius: 16, padding: 24, maxWidth: 380, width: "100%", textAlign: "center" }}>
        <div style={{ fontSize: 30, marginBottom: 8 }}>🔌</div>
        <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 8 }}>NAS 沒有連上</div>
        <p style={{ fontSize: 14, color: "#555", lineHeight: 1.7, margin: "0 0 18px" }}>這次沒有歸檔。請聯絡阿寧把 NAS 連上，連好之後再按一次「歸檔」。</p>
        <button style={S.btn} onClick={onClose}>知道了</button>
      </div>
    </div>
  );
}

function Upload({ supa, d, onDone }) {
  const [file, setFile] = useState(null), [busy, setBusy] = useState(false), [nas, setNas] = useState(false);
  const pick = async (e) => {
    const input = e.target, fs = [...(input.files || [])];
    if (!fs.length) return;
    const pdf = fs.every(f => f.type === "application/pdf"), img = fs.every(f => ["image/jpeg", "image/png"].includes(f.type));
    if (!(pdf && fs.length === 1) && !img) { alert("請選一個 PDF，或一到多張 JPG／PNG（依選取順序成頁）"); input.value = ""; return; }
    setBusy(true);
    try { setFile({ buf: pdf ? await fs[0].arrayBuffer() : await imagesToPdf(fs), name: pdf ? fs[0].name : `${fs.length} 張圖片` }); }
    catch (err) { alert("❌ " + err.message); input.value = ""; } finally { setBusy(false); }
  };
  const go = async () => {
    setBusy(true);
    try { const r = await archiveDoc(supa, d.id, file.buf); alert(`✅ 已歸檔到 NAS\n${r.name}`); await onDone(); }
    catch (err) { if (err.message === "NAS_OFFLINE") setNas(true); else alert("❌ " + err.message); }
    finally { setBusy(false); }
  };
  return (
    <div style={{ marginTop: 10 }}>
      <p style={{ ...S.hint, margin: "0 0 6px", overflowWrap: "anywhere" }}>檔名：{fileName(d)}</p>
      <div style={S.row}>
        <input type="file" accept="application/pdf,image/jpeg,image/png" multiple disabled={busy} onChange={pick} aria-label={`上傳 ${d.doc_no} 的掃描檔`} style={{ maxWidth: "100%" }} />
        <button style={{ ...S.btn, opacity: file ? 1 : 0.4 }} disabled={busy || !file} onClick={go}>{busy ? "處理中⋯" : "歸檔"}</button>
      </div>
      {nas && <NasDown onClose={() => setNas(false)} />}
    </div>
  );
}

export default function Docs({ supa }) {
  const [list, setList] = useState(null), [f, setF] = useState({ subject: "", issuer: "", issued_on: "", note: "" }), [busy, setBusy] = useState(false), [q, setQ] = useState("");
  const load = async () => {
    const { data, error } = await supa.from("official_docs").select("*").order("id", { ascending: false }).limit(500);
    if (error) { alert("❌ " + error.message); return; }
    setList(data);
  };
  useEffect(() => { load(); }, []);
  const take = async () => {
    setBusy(true);
    try {
      const { data, error } = await supa.rpc("doc_take", { p_subject: f.subject, p_issuer: f.issuer, p_issued_on: f.issued_on || null, p_note: f.note || null });
      if (error) { alert("❌ " + error.message); return; }
      alert(`✅ 已領號：${data.doc_no}（流水號 ${data.archive_no}）\n請在公文右上角寫上編號，掃描後在下方上傳歸檔。`);
      setF({ subject: "", issuer: "", issued_on: "", note: "" }); await load();
    } finally { setBusy(false); }
  };
  const voidIt = async (d) => {
    const why = prompt(`作廢 ${d.doc_no}？請寫原因`);
    if (!why?.trim()) return;
    const { error } = await supa.rpc("doc_void", { p_id: d.id, p_rev: d.rev, p_reason: why });
    if (error) alert("❌ " + error.message);
    await load();
  };
  const ok = f.subject.trim() && f.issuer.trim();
  const shown = (list || []).filter(d => !q.trim() || [d.doc_no, d.archive_no, d.subject, d.issuer, d.note].some(x => String(x || "").includes(q.trim())));
  return (
    <div>
      <h2 style={S.h2}>📨 歸檔公文函</h2>
      <div style={S.card}>
        <h3 style={S.h3}>領號</h3>
        <div style={S.grid}>
          <label><span style={S.lbl}>主旨</span><input style={S.inp} value={f.subject} maxLength={200} placeholder="例如：販賣業醫療器材商許可執照" onChange={e => setF({ ...f, subject: e.target.value })} /></label>
          <label><span style={S.lbl}>發文機關</span><input style={S.inp} value={f.issuer} maxLength={100} placeholder="例如：台北市政府衛生局" onChange={e => setF({ ...f, issuer: e.target.value })} /></label>
          <label><span style={S.lbl}>發文日期（選填）</span><input style={S.inp} type="date" value={f.issued_on} onChange={e => setF({ ...f, issued_on: e.target.value })} /></label>
          <label><span style={S.lbl}>備註（選填）</span><input style={S.inp} value={f.note} maxLength={500} onChange={e => setF({ ...f, note: e.target.value })} /></label>
        </div>
        <button style={{ ...S.btn, opacity: ok ? 1 : 0.4 }} disabled={busy || !ok} onClick={take}>領公文函號</button>
        <p style={{ ...S.hint, marginBottom: 0 }}>領號後登記表「公文函」分頁會自動新增一列；上傳掃描檔後存進 NAS「公文函&其他」並填好歸檔位置。</p>
      </div>
      <div style={S.card}>
        <div style={{ ...S.row, justifyContent: "space-between", marginBottom: 8 }}>
          <h3 style={{ ...S.h3, margin: 0 }}>公文函</h3>
          <input style={{ ...S.inp, width: 220 }} placeholder="搜尋編號、主旨、機關" value={q} onChange={e => setQ(e.target.value)} aria-label="搜尋公文函" />
        </div>
        {list === null ? <p style={S.hint}>載入中⋯</p> : !shown.length ? <p style={S.hint}>{list.length ? "沒有符合的公文函" : "還沒有公文函"}</p> : shown.map(d => (
          <div key={d.id} style={{ borderTop: "1px solid #F0F0F0", padding: "12px 0" }}>
            <div style={{ ...S.row, justifyContent: "space-between" }}>
              <span style={{ minWidth: 0, flex: 1 }}>
                <b style={{ fontSize: 14, color: "#1a1a2e", overflowWrap: "anywhere" }}>{d.subject}</b>
                <span style={{ display: "block", fontSize: 12, color: "#777" }}>{[d.archive_no, d.doc_no, d.issuer, d.issued_on].filter(Boolean).join("・")}</span>
              </span>
              <span style={{ fontSize: 12, fontWeight: 700, color: COLOR[d.status], border: `1px solid ${COLOR[d.status]}`, borderRadius: 20, padding: "2px 10px" }}>{d.status}</span>
            </div>
            {d.status === "已領號" && <><Upload supa={supa} d={d} onDone={load} /><button style={{ ...S.btn2, marginTop: 8, fontSize: 12, padding: "5px 10px" }} onClick={() => voidIt(d)}>作廢</button></>}
            {d.location && <p style={{ ...S.hint, margin: "6px 0 0", overflowWrap: "anywhere" }}>歸檔位置：{d.location}</p>}
            {d.sheet_error && <p style={{ ...S.hint, margin: "6px 0 0", color: "#C33" }}>{d.sheet_error}</p>}
            {d.note && <p style={{ ...S.hint, margin: "6px 0 0" }}>備註：{d.note}</p>}
          </div>
        ))}
      </div>
    </div>
  );
}
