#!/usr/bin/env node
// 合約部門可自選（只打本機）。先 supabase db reset＋migrate-users --keep-password
import { createClient } from "@supabase/supabase-js";
import { execFileSync } from "node:child_process";
const ANON = process.env.LOCAL_ANON_KEY; if (!ANON) { console.error("請設定 LOCAL_ANON_KEY"); process.exit(1); }
let pass = 0, fail = 0;
const check = (n, ok, x = "") => { ok ? pass++ : fail++; console.log(`${ok ? "✅" : "❌"} ${n}${!ok && x ? " → " + x : ""}`); };
const sql = (q) => execFileSync("docker", ["exec", "supabase_db_mamibuy-invoice", "psql", "-U", "postgres", "-v", "ON_ERROR_STOP=1", "-qtAc", q]).toString().trim();
const client = () => createClient("http://127.0.0.1:54321", ANON, { auth: { persistSession: false } });
const login = async (e, p) => { const c = client(); const { error } = await c.auth.signInWithPassword({ email: e, password: p }); if (error) throw error; return c; };
const who = { 申請人: ["applicant", "App123", "測試申請者"], 主管: ["manager", "Mgr123", "測試主管"], 行政: ["clerk", "Clk123", "測試行政"], 財務: ["finance", "Fin123", "測試財務"], 管理員: ["admin", "Admin1", "測試管理員"] };
const D = Object.fromEntries(sql("select code||'='||id from departments").split("\n").map(x => x.split("=")).map(([a, b]) => [a, Number(b)]));
const user = (n) => sql(`select id from users where name='${n}'`), get = (i) => JSON.parse(sql(`select row_to_json(c) from contracts c where id=${i}`));
const ST = sql("select id from companies where short_name='紳太'"), SEAL = sql(`select id from seals where company_id=${ST} and kind='大章'`);
const base = { title: "部門測試", counterparty: "對方", starts_on: "2026-12-01", ends_on: "2027-11-30", summary: "摘要", company_ids: [ST], seal_ids: [SEAL], kind: "制式", seal_mode: "紙本", copies: 1, is_final: true, file_name: "a.pdf", file_sha256: "a".repeat(64), marks: [{ page: 1, seal_id: Number(SEAL), x_mm: 100, y_mm: 200, rotate: 0 }] };
const save = (c, i, d = {}) => c.rpc("contract_save", { p_id: i, p_rev: i ? get(i).rev : null, p: { ...base, ...d } });
const bad = (r, w) => !!r.error && r.error.message.includes(w), msg = (r) => r.error?.message || "沒有被擋";
const C = {}; for (const [k, [m, p]] of Object.entries(who)) C[k] = await login(`${m}@test.local`, `LocalTest-${p}`);
let r;
for (const k of Object.keys(who)) {
  r = await save(C[k], null); check(`${k}沒預設又沒選會擋`, bad(r, "請選部門"), msg(r));
  r = await save(C[k], null, { dept_id: D.EG }); check(`${k}沒預設也能自己選`, !r.error && get(r.data).dept_id === D.EG, msg(r));
  sql(`insert into user_departments(user_id,dept_id) values (${user(who[k][2])},${D.BD})`);
  r = await save(C[k], null); check(`${k}沒選就用預設 BD`, !r.error && get(r.data).dept_id === D.BD, msg(r));
  for (const x of Object.keys(D)) { r = await save(C[k], null, { dept_id: D[x] }); check(`${k}可選 ${x}`, !r.error && get(r.data).dept_id === D[x], msg(r)); }
}
const P = C.申請人;
check("選別的不會改掉預設", Number(sql(`select dept_id from user_departments where user_id=${user("測試申請者")}`)) === D.BD);
for (const [n, v] of [["不存在", 99999], ["負數", -1]]) { r = await save(P, null, { dept_id: v }); check(`部門${n}會擋`, bad(r, "不存在"), msg(r)); }
r = await save(P, null, { dept_id: "x" }); check("部門不是數字會擋", !!r.error);
r = await save(P, null, { dept_id: "" }); check("空字串當沒選", !r.error && get(r.data).dept_id === D.BD, msg(r));
const k = r.data;
r = await save(P, k, { dept_id: D.PN }); check("草稿可以換部門", !r.error && get(k).dept_id === D.PN, msg(r));
r = await save(P, k); check("沒帶部門就維持原樣（舊網站）", !r.error && get(k).dept_id === D.PN, msg(r));
r = await save(C.管理員, k, { dept_id: D.BD }); check("別人不能換", !!r.error && get(k).dept_id === D.PN);
r = await client().rpc("contract_save", { p_id: null, p_rev: null, p: { ...base, dept_id: D.PN } }); check("未登入不能存", !!r.error);
sql(`update departments set active=false where code in ('EG','PN')`);
r = await save(P, k, { dept_id: D.EG }); check("不能換成停用的部門", bad(r, "停用"), msg(r));
r = await save(P, null, { dept_id: D.EG }); check("新申請不能選停用的部門", bad(r, "停用"), msg(r));
r = await save(P, k, { dept_id: D.PN }); check("部門停用的舊草稿仍能存", !r.error, msg(r));
r = await P.rpc("contract_submit", { p_id: k, p_rev: get(k).rev }); check("但不能送出", bad(r, "停用"), msg(r));
sql(`update departments set active=true`);
// ── 送出後：主管、編號跟著選的部門，不能再換 ──
sql(`insert into contract_files(sha256,uploader_id,bytes,pages) values ('${"a".repeat(64)}',${user("測試申請者")},1000,'[{"w":210,"h":297}]')`);
const uM = user("測試主管"), uA = user("測試管理員");
sql(`insert into user_duties(user_id,duty,dept_id) values (${uM},'dept_head',${D.PN}),(${uA},'dept_head',${D.BD})`);
sql(`insert into user_duties(user_id,duty) values (${uA},'contract_admin')`); sql(`insert into user_duties(user_id,duty,seal_id) values (${uA},'seal_keeper',${SEAL})`);
r = await P.rpc("contract_submit", { p_id: k, p_rev: get(k).rev }); check("選 PN 送得出去", !r.error, msg(r));
const todo = async (c) => (await c.rpc("contract_todo")).data.some(x => x.contract_id === k);
check("送給 PN 主管", await todo(C.主管)); check("不會送給預設部門 BD 的主管", !(await todo(C.管理員)));
check("編號開頭是 PN", sql(`select d.code from contracts c join departments d on d.id=c.dept_id where c.id=${k}`) === "PN" && sql(`select prefix from (select d.code||to_char(contract_submit_date(c.id),'YYMMDD') prefix from contracts c join departments d on d.id=c.dept_id where c.id=${k}) t`).startsWith("PN"));
r = await save(P, k, { dept_id: D.BD }); check("簽核中不能改", !!r.error);
r = await C.主管.rpc("contract_act", { p_id: k, p_rev: get(k).rev, p_action: "退回", p_checks: {}, p_comment: "改" }); check("主管退回", !r.error, msg(r));
r = await save(P, k, { dept_id: D.BD }); check("退回後不能換部門", bad(r, "不能換部門") && get(k).dept_id === D.PN, msg(r));
r = await save(P, k, { dept_id: D.PN, title: "改名" }); check("退回後同部門能改內容", !r.error, msg(r));
r = await save(P, k); check("退回後沒帶部門能改（舊網站）", !r.error, msg(r));
check("前後都不能直接改表", !!(await P.from("contracts").update({ dept_id: D.BD }).eq("id", k)).error);
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
