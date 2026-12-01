#!/usr/bin/env node
// 合約用印第 2B 期：檔案登記、框位檢查、機器人帳號（只打本機）。先 supabase db reset＋migrate-users --keep-password
import { createClient } from "@supabase/supabase-js";
import { execFileSync } from "node:child_process";
const URL = "http://127.0.0.1:54321", ANON = process.env.LOCAL_ANON_KEY, SRV = process.env.LOCAL_SERVICE_KEY;
if (!ANON || !SRV) { console.error("請設定 LOCAL_ANON_KEY、LOCAL_SERVICE_KEY"); process.exit(1); }
let pass = 0, fail = 0;
const check = (n, ok, x = "") => { ok ? pass++ : fail++; console.log(`${ok ? "✅" : "❌"} ${n}${!ok && x ? " → " + x : ""}`); };
const sql = (q) => execFileSync("docker", ["exec", "supabase_db_mamibuy-invoice", "psql", "-U", "postgres", "-v", "ON_ERROR_STOP=1", "-tAc", q]).toString().trim();
const client = (k = ANON) => createClient(URL, k, { auth: { persistSession: false } });
const login = async (e, p) => { const c = client(); const { error } = await c.auth.signInWithPassword({ email: e, password: p }); if (error) throw error; return c; };
const A = await login("admin@test.local", "LocalTest-Admin1"), M = await login("manager@test.local", "LocalTest-Mgr123"), F = await login("finance@test.local", "LocalTest-Fin123");
const P = await login("applicant@test.local", "LocalTest-App123"), N = client();
const { data: bu, error: be } = await client(SRV).auth.admin.createUser({ email: "bot@test.local", password: "LocalTest-Bot123", email_confirm: true });
if (be) throw be;
const B = await login("bot@test.local", "LocalTest-Bot123");
const id = (n) => Number(sql(`select id from users where name='${n}'`));
const uA = id("測試管理員"), uP = id("測試申請者"), uM = id("測試主管"), uX = id("已停用者");
const PN = Number(sql("select id from departments where code='PN'")), ST = Number(sql("select id from companies where short_name='紳太'"));
const [big, small] = ["大章", "小章"].map(k => Number(sql(`select id from seals where company_id=${ST} and kind='${k}'`)));
sql(`insert into user_departments(user_id,dept_id) values (${uP},${PN}),(${uM},${PN})`);
sql(`insert into user_duties(user_id,duty,dept_id) values (${uA},'dept_head',${PN}); insert into user_duties(user_id,duty) select ${uA},x from unnest(array['contract_finance','contract_admin','chairman']) x; insert into user_duties(user_id,duty,seal_id) values (${uA},'seal_keeper',${big}),(${uA},'seal_keeper',${small})`);
const sha = (c) => c.repeat(64), A4 = { w: 210, h: 297 };
const bad = (r, w) => !!r.error && (!w || r.error.message.includes(w)), msg = (r) => r.error?.message || "沒有被擋";
const reg = (c, s, u, pages = [A4, A4], bytes = 10) => c.rpc("contract_bot_file", { p_sha: s, p_uploader: u, p_bytes: bytes, p_pages: pages });
const rev = (i) => Number(sql(`select rev from contracts where id=${i}`));
const base = { title: "t", counterparty: "c", starts_on: "2026-12-01", ends_on: "2027-11-30", summary: "s", company_ids: [ST], seal_ids: [big], kind: "非制式", seal_mode: "紙本", copies: 1, is_final: true, file_name: "a.pdf", file_sha256: sha("a"), marks: [{ page: 1, seal_id: big, x_mm: 100, y_mm: 200, rotate: 0 }] };
const save = (c, i, d = {}) => c.rpc("contract_save", { p_id: i, p_rev: i ? rev(i) : null, p: { ...base, ...d } });
const submit = (c, i) => c.rpc("contract_submit", { p_id: i, p_rev: rev(i) });
const shaOf = async (c, i) => (await c.rpc("contract_file_sha", { p_id: i })).data;

// ── 機器人帳號 ──
let r = await reg(B, sha("a"), uP); check("還沒登記的機器人不能登記檔案", bad(r, "權限"), msg(r));
sql(`insert into contract_bots values ('${bu.user.id}','test')`);
check("未登入不能登記檔案", bad(await reg(N, sha("a"), uP)));
for (const t of ["users", "projects", "vendors", "contracts", "contract_steps", "companies", "audit_log"]) { const q = await B.from(t).select("id").limit(1); check(`機器人讀不到 ${t}`, !!q.error || q.data.length === 0); }
for (const t of ["contract_bots", "contract_files"]) for (const [n, c] of [["機器人", B], ["admin", A], ["未登入", N]]) check(`${n} 不能直接讀 ${t}`, !!(await c.from(t).select("*").limit(1)).error);
check("機器人不能存合約", bad(await B.rpc("contract_save", { p_id: null, p_rev: null, p: base })));
check("機器人不能新增廠商", bad(await B.from("vendors").insert({ name: "x" })));
check("機器人不能新增發票申請", bad(await B.from("projects").insert({ title: "x", applicant: "測試申請者" })));
check("admin 不能自己登記機器人", !!(await A.from("contract_bots").insert({ auth_id: bu.user.id })).error);
check("內部函式沒開給登入者", sql("select count(*) from pg_proc where proname in ('contract_is_bot','contract_file_guard') and has_function_privilege('authenticated',oid,'execute')") === "0");
check("未登入不能呼叫任何 contract 函式", sql("select count(*) from pg_proc where pronamespace='public'::regnamespace and proname like 'contract\\_%' and has_function_privilege('anon',oid,'execute')") === "0");
r = await reg(B, sha("a"), uP); check("機器人可登記", !r.error, msg(r)); r = await reg(B, sha("a"), uP); check("重複登記沒事", !r.error && sql("select count(*) from contract_files") === "1");
r = await reg(B, sha("a"), uX); check("停用帳號的檔不能登記", bad(r, "停用"), msg(r)); check("雜湊格式錯被擋", bad(await reg(B, "x", uP))); check("沒有頁被擋", bad(await reg(B, sha("c"), uP, []))); check("201 頁被擋", bad(await reg(B, sha("c"), uP, Array(201).fill(A4)))); check("0 bytes 被擋", bad(await reg(B, sha("c"), uP, [A4], 0)));

// ── 送出檢查 ──
const k = (await save(P, null)).data;
await save(P, k, { file_sha256: sha("e") }); r = await submit(P, k); check("沒上傳過的檔不能送出", bad(r, "上傳"), msg(r));
await reg(B, sha("b"), uM); await save(P, k, { file_sha256: sha("b") }); r = await submit(P, k); check("別人上傳的檔不能拿來送", bad(r, "上傳"), msg(r));
check("填別人檔案的雜湊也看不到檔", await shaOf(P, k) === null);
const mk = (o) => [{ page: 1, seal_id: big, x_mm: 100, y_mm: 200, rotate: 0, ...o }];
for (const [n, m, w] of [["沒有框位", [], "每顆"], ["第 0 頁", mk({ page: 0 }), "頁數"], ["第 3 頁（只有 2 頁）", mk({ page: 3 }), "頁數"], ["負的頁數", mk({ page: -1 }), "格式"], ["小數頁", mk({ page: 1.5 }), "格式"], ["x 超出", mk({ x_mm: 211 }), "超出頁面"], ["y 負的", mk({ y_mm: -1 }), "超出頁面"], ["x 是文字", mk({ x_mm: "100" }), "格式"], ["x 沒填", mk({ x_mm: null }), "格式"], ["怪角度", mk({ rotate: 45 }), "格式"], ["沒申請的章", [...mk(), ...mk({ seal_id: small })], "沒有申請"], ["不是物件", [1], "格式"], ["null", [null], "格式"], ["超大頁數", mk({ page: 99999999999 }), "格式"], ["501 個", Array(501).fill(mk()[0]), "太多"]]) {
  await save(P, k, { marks: m }); r = await submit(P, k); check(`框位：${n} 被擋`, bad(r, w), msg(r));
}
await save(P, k, { seal_ids: [big, small] }); r = await submit(P, k); check("兩顆章只框一顆被擋", bad(r, "每顆"), msg(r));
check("被擋之後還是草稿、沒有紀錄", sql(`select status||(select count(*) from contract_steps where contract_id=${k}) from contracts where id=${k}`) === "草稿0");
await save(P, k); r = await submit(P, k); check("檔案與框位都對可送出", !r.error, msg(r));
// ── 看檔 ──
check("申請人看得到檔", await shaOf(P, k) === sha("a")); check("輪到的主管看得到檔", await shaOf(A, k) === sha("a"));
check("無關的人看不到檔", await shaOf(F, k) === null); check("機器人看不到檔", await shaOf(B, k) === null); check("未登入看不到檔", !!(await N.rpc("contract_file_sha", { p_id: k })).error);
const d = (await save(M, null, { file_sha256: sha("b") })).data; check("草稿的檔只有本人看得到", await shaOf(M, d) === sha("b") && await shaOf(A, d) === null);
// ── 退回重送也會檢查 ──
await A.rpc("contract_act", { p_id: k, p_rev: rev(k), p_action: "退回", p_checks: {}, p_comment: "x" });
await save(P, k, { file_sha256: sha("f") }); r = await submit(P, k); check("退回後換成沒上傳的檔被擋", bad(r, "上傳"), msg(r));
await save(P, k); r = await submit(P, k); check("換回來可重送", !r.error, msg(r));
sql("delete from contract_bots"); r = await reg(B, sha("c"), uP); check("移除登記後機器人立刻失效", bad(r, "權限"), msg(r));
check("檔案登記有異動紀錄", Number(sql("select count(*) from audit_log where table_name='contract_files'")) >= 2);
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
