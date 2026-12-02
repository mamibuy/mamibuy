// 合約查詢：合約登記表各合約分頁的副本（mini 每 30 分鐘匯入），可以搜尋、看整列、開 NAS 上的檔
import { Fragment, useEffect, useMemo, useState } from "react";
import { S } from "./Contracts.jsx";
import { indexFile } from "./files.js";

const PAGE = 50;
const fold = (s) => String(s || "").normalize("NFKC").toLowerCase().replace(/[\s/_-]/g, "");

export default function ContractSearch({ supa }) {
  const [all, setAll] = useState(null), [q, setQ] = useState(""), [tab, setTab] = useState(""), [open, setOpen] = useState(null), [n, setN] = useState(PAGE), [busy, setBusy] = useState(false), [nas, setNas] = useState(false), [many, setMany] = useState(null);
  useEffect(() => {
    (async () => {
      // 分批讀完（約 4,000 列）
      const out = [];
      for (let from = 0; ; from += 1000) {
        const { data, error } = await supa.from("contract_index").select("*").order("tab").order("row_no", { ascending: false }).range(from, from + 999);
        if (error) { alert("❌ " + error.message); setAll([]); return; }
        out.push(...data);
        if (data.length < 1000) break;
      }
      setAll(out);
    })();
  }, []);
  const tabs = useMemo(() => [...new Set((all || []).map(x => x.tab))], [all]);
  const when = useMemo(() => (all || []).reduce((m, x) => x.synced_at > m ? x.synced_at : m, ""), [all]);
  const hits = useMemo(() => {
    const k = fold(q);
    return (all || []).filter(x => (!tab || x.tab === tab) && (!k || fold([x.no, x.title, x.counterparty, x.archive, x.applicant, ...Object.values(x.cells || {})].join("|")).includes(k)));
  }, [all, q, tab]);
  useEffect(() => setN(PAGE), [q, tab]);
  const openFile = async (x, pick) => {
    setBusy(true);
    try {
      const r = await indexFile(supa, x.tab, x.row_no, pick);
      if (r.many) { setMany({ x, list: r.many }); return; }
      setMany(null);
      const u = URL.createObjectURL(r.blob), a = Object.assign(document.createElement("a"), { href: u, target: "_blank", rel: "noopener" }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 600000);
    } catch (e) { if (e.message === "NAS_OFFLINE") setNas(true); else alert("❌ " + e.message); }
    finally { setBusy(false); }
  };
  return (
    <div>
      <h2 style={S.h2}>🔎 合約查詢</h2>
      <div style={S.card}>
        <div style={S.row}>
          <input style={{ ...S.inp, flex: "1 1 240px", width: "auto" }} placeholder="搜尋合約編號、名稱、客戶、流水號、領號人⋯" value={q} onChange={e => setQ(e.target.value)} aria-label="搜尋合約" autoFocus />
          <select style={{ ...S.inp, width: "auto", flex: "0 1 220px" }} value={tab} onChange={e => setTab(e.target.value)} aria-label="分頁">
            <option value="">全部分頁</option>{tabs.map(t => <option key={t} value={t}>{t}</option>)}
          </select>
        </div>
        <p style={{ ...S.hint, marginBottom: 0 }}>{all === null ? "載入中⋯" : `共 ${hits.length.toLocaleString()} 筆${when ? `・資料來自合約登記表，更新於 ${new Date(when).toLocaleString("zh-TW", { hour12: false })}（每 30 分鐘更新）` : "・還沒有匯入資料"}`}</p>
      </div>
      {all !== null && <div style={S.card}>
        {!hits.length ? <p style={S.hint}>沒有符合的合約</p> : hits.slice(0, n).map(x => {
          const k = `${x.tab}|${x.row_no}`, on = open === k;
          return (
            <div key={k} style={{ borderTop: "1px solid #F0F0F0" }}>
              <button onClick={() => setOpen(on ? null : k)} aria-expanded={on} style={{ width: "100%", textAlign: "left", background: "none", border: "none", padding: "12px 0", cursor: "pointer", display: "flex", gap: 10, alignItems: "flex-start" }}>
                <span style={{ minWidth: 0, flex: 1 }}>
                  <b style={{ fontSize: 14, color: "#1a1a2e", overflowWrap: "anywhere" }}>{x.title || x.counterparty || "（沒有名稱）"}</b>
                  <span style={{ display: "block", fontSize: 12, color: "#777", overflowWrap: "anywhere" }}>{[x.archive && `#${x.archive}`, x.no, x.counterparty, x.taken_on, x.applicant].filter(Boolean).join("・")}</span>
                </span>
                <span style={{ fontSize: 11, color: "#888", whiteSpace: "nowrap" }}>{x.tab}{x.status ? `・${x.status}` : ""}</span>
              </button>
              {on && <div style={{ padding: "0 0 14px" }}>
                <dl style={{ display: "grid", gridTemplateColumns: "max-content 1fr", gap: "4px 14px", margin: "0 0 10px", fontSize: 13 }}>
                  {Object.entries(x.cells || {}).map(([h, v]) => <Fragment key={h}><dt style={{ color: "#888" }}>{h}</dt><dd style={{ margin: 0, color: "#333", overflowWrap: "anywhere", whiteSpace: "pre-wrap" }}>{v}</dd></Fragment>)}
                  <dt style={{ color: "#888" }}>登記表位置</dt><dd style={{ margin: 0, color: "#333" }}>「{x.tab}」第 {x.row_no} 列</dd>
                </dl>
                <button style={S.btn2} disabled={busy} onClick={() => openFile(x)}>{busy ? "找檔中⋯" : "開啟 NAS 上的檔案"}</button>
              </div>}
            </div>
          );
        })}
        {hits.length > n && <button style={{ ...S.btn2, marginTop: 12 }} onClick={() => setN(n + PAGE)}>再顯示 {Math.min(PAGE, hits.length - n)} 筆</button>}
      </div>}
      {many && <div role="dialog" aria-modal="true" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 400, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 16, padding: 20, maxWidth: 520, width: "100%" }}>
          <h3 style={S.h3}>NAS 上找到 {many.list.length} 個檔案，要開哪一個？</h3>
          {many.list.map(p => <button key={p} style={{ ...S.btn2, display: "block", width: "100%", textAlign: "left", marginBottom: 8, whiteSpace: "normal", overflowWrap: "anywhere" }} disabled={busy} onClick={() => openFile(many.x, p)}>{p}</button>)}
          <button style={S.btn} onClick={() => setMany(null)}>取消</button>
        </div>
      </div>}
      {nas && <div role="dialog" aria-modal="true" style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.4)", zIndex: 400, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
        <div style={{ background: "#fff", borderRadius: 16, padding: 24, maxWidth: 380, width: "100%", textAlign: "center" }}>
          <div style={{ fontSize: 30, marginBottom: 8 }}>🔌</div>
          <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 8 }}>NAS 沒有連上</div>
          <p style={{ fontSize: 14, color: "#555", lineHeight: 1.7, margin: "0 0 18px" }}>請聯絡阿寧把 NAS 連上，之後再開一次。</p>
          <button style={S.btn} onClick={() => setNas(false)}>知道了</button>
        </div>
      </div>}
    </div>
  );
}
