// 勞報後端（mini 上的 mamibuy-sign）的 API。登入憑證用發票系統這一個（Supabase），後端自己驗證
export const LABOR_URL = (import.meta.env.VITE_LABOR_API_URL || "https://mamibuy.new-chimei.com").replace(/\/$/, "");
const token = async (supa) => {
  const { data } = await supa.auth.getSession();
  const t = data?.session?.access_token;
  if (!t) throw new Error("請重新登入");
  return t;
};
async function req(supa, path, { method = "GET", json, form } = {}) {
  const headers = { Authorization: `Bearer ${await token(supa)}` };
  if (json !== undefined) headers["Content-Type"] = "application/json";
  // 連線短暫斷掉時自動再試（只限讀取；送出、寄信這類動作不重送，免得做兩次）
  const waits = method === "GET" ? [1500, 3000] : [];
  let r;
  for (let i = 0; ; i++) {
    try { r = await fetch(LABOR_URL + "/api" + path, { method, headers, body: form || (json !== undefined ? JSON.stringify(json) : undefined) }); break; }
    catch { if (i >= waits.length) throw new Error("連不到後台系統（mini），請稍後再試"); await new Promise((ok) => setTimeout(ok, waits[i])); }
  }
  if (!r.ok) throw new Error((await r.json().catch(() => null))?.error || `後台系統錯誤（${r.status}）`);
  return r;
}
export const api = {
  get: async (supa, path) => (await req(supa, path)).json(),
  send: async (supa, path, json, method = "POST") => (await req(supa, path, { method, json })).json(),
  form: async (supa, path, form) => (await req(supa, path, { method: "POST", form })).json(),
  blob: async (supa, path) => (await req(supa, path)).blob(),
  // 下載檔案（Word、PDF、匯款檔、zip）：有時候後端回的是 JSON（例如匯款前要確認的問題），交給呼叫的人處理
  file: async (supa, path, json) => {
    const r = await req(supa, path, json === undefined ? {} : { method: "POST", json });
    if ((r.headers.get("content-type") || "").includes("application/json")) return { json: await r.json() };
    const cd = r.headers.get("content-disposition") || "", m = /filename\*=UTF-8''([^;]+)/.exec(cd);
    return { blob: await r.blob(), name: m ? decodeURIComponent(m[1]) : "download" };
  },
};
export const save = ({ blob, name }) => {
  const u = URL.createObjectURL(blob), a = Object.assign(document.createElement("a"), { href: u, download: name });
  document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000);
};
