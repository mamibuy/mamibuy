#!/usr/bin/env node
// 合約用印第 2B 期：取號保留與登記表同步函式（只打本機）。先 supabase db reset＋migrate-users --keep-password
import { createClient } from "@supabase/supabase-js";
import { execFileSync } from "node:child_process";
const URL = "http://127.0.0.1:54321", ANON = process.env.LOCAL_ANON_KEY, SRV = process.env.LOCAL_SERVICE_KEY;
if (!ANON || !SRV) { console.error("請設定 LOCAL_ANON_KEY、LOCAL_SERVICE_KEY"); process.exit(1); }
let pass = 0, fail = 0;
const check = (n, ok, x = "") => { ok ? pass++ : fail++; console.log(`${ok ? "✅" : "❌"} ${n}${!ok && x ? " → " + x : ""}`); };
const sql = (q) => execFileSync("docker", ["exec", "supabase_db_mamibuy-invoice", "psql", "-U", "postgres", "-v", "ON_ERROR_STOP=1", "-qtAc", q]).toString().trim();
const client = (k = ANON) => createClient(URL, k, { auth: { persistSession: false } });
const login = async (e, p) => { const c = client(); const { error } = await c.auth.signInWithPassword({ email: e, password: p }); if (error) throw error; return c; };
const [A, F, P] = await Promise.all([login("admin@test.local", "LocalTest-Admin1"), login("finance@test.local", "LocalTest-Fin123"), login("applicant@test.local", "LocalTest-App123")]), N = client();
const { data: bu } = await client(SRV).auth.admin.createUser({ email: "bot@test.local", password: "LocalTest-Bot123", email_confirm: true });
sql(`insert into contract_bots values ('${bu.user.id}','t')`);
const B = await login("bot@test.local", "LocalTest-Bot123");
const uP = sql("select id from users where name='測試申請者'"), uA = sql("select id from users where name='測試管理員'"), PN = sql("select id from departments where code='PN'");
sql(`insert into user_departments(user_id,dept_id) values (${uP},${PN})`);
const mk = (title, st = "簽核中", dept = PN, at = "2026-11-30 10:00+08") => { const i = sql(`insert into contracts(applicant_id,dept_id,title,status,step,starts_on,ends_on) values (${uP},${dept},'${title}','${st}','dept_head','2026-12-01','2027-11-30') returning id`); if (at) sql(`insert into contract_steps(contract_id,round,step,action,actor_id,at) values (${i},1,'applicant','送出',${uP},'${at}')`); return Number(i); };
const msg = (r) => r.error?.message || JSON.stringify(r.data), bad = (r, w) => !!r.error && r.error.message.includes(w);
const AR = Array.from({ length: 50 }, (_, i) => String(29 + i).padStart(3, "0"));
const jobs = async () => (await B.rpc("contract_bot_jobs")).data;
const rsv = (i, d = {}, c = B) => c.rpc("contract_bot_reserve", { p_id: i, p_seen_seq: 0, p_archives: AR, p_data: { title: "x" }, p_again: null, ...d });
const syn = (i, no, data = {}, c = B) => c.rpc("contract_bot_synced", { p_id: i, p_no: no, p_data: data });
const c1 = mk("一"), c2 = mk("二"), draft = mk("草", "草稿", PN, null), late = mk("跨日", "簽核中", PN, "2026-11-30 23:59:59+08"), next = mk("隔日", "簽核中", PN, "2026-12-01 00:00+08");
// ── 權限 ──
for (const [n, c] of [["申請人", P], ["管理員", A], ["財務", F], ["未登入", N]]) {
  for (const [f, a] of [["contract_bot_jobs", {}], ["contract_bot_reserve", { p_id: c1, p_seen_seq: 0, p_archives: ["001"], p_data: {}, p_again: null }], ["contract_bot_synced", { p_id: c1, p_no: "PN261130001", p_data: {} }], ["contract_bot_error", { p_id: c1, p_message: "x" }]])
    check(`${n}不能呼叫 ${f}`, !!(await c.rpc(f, a)).error);
  check(`${n}讀不到保留表`, !!(await c.from("contract_register").select("*")).error);
}
check("機器人讀不到保留表與合約", !!(await B.from("contract_register").select("*")).error && !(await B.from("contracts").select("*")).data?.length);
check("機器人不能直接寫編號", !!(await B.rpc("contract_assign_no", { p_id: c1, p_no: "PN261130001", p_archive: null })).error);
for (const f of ["contract_register_data", "contract_submit_date"]) check(`${f} 不開放`, !!(await A.rpc(f, { p_id: c1, c: {} })).error);
// ── 待辦 ──
let j = await jobs();
check("待辦只有送出過的", j.length === 4 && !j.some(x => x.id === draft), JSON.stringify(j.map(x => x.id)));
check("前綴用申請日（台北）", j.find(x => x.id === late).prefix === "PN261130" && j.find(x => x.id === next).prefix === "PN261201");
check("內容有日期、期間、申請人", j[0].data.date === "2026/11/30" && j[0].data.period === "2026/12/01～2027/11/30" && j[0].data.applicant === "測試申請者");
// ── 保留 ──
let r = await rsv(draft); check("草稿不能取號", bad(r, "不能取號"), msg(r));
for (const [n, d] of [["序號負數", { p_seen_seq: -1 }], ["序號 1000", { p_seen_seq: 1000 }], ["序號空的", { p_seen_seq: null }], ["流水號空的", { p_archives: [] }], ["流水號 null", { p_archives: null }], ["流水號不是數字", { p_archives: ["029", "A1"] }], ["流水號過長", { p_archives: ["123456789"] }], ["流水號太多", { p_archives: Array(51).fill("1") }], ["內容不是物件", { p_data: [] }]]) { r = await rsv(c1, d); check(`擋下：${n}`, bad(r, "不合理"), msg(r)); }
r = await rsv(c1, { p_seen_seq: 999 }); check("當天 999 用完會擋", bad(r, "用完"), msg(r));
r = await rsv(c1, { p_seen_seq: 4 }); check("接續登記表最大號", r.data?.no === "PN261130005" && r.data.archive === "029", msg(r));
r = await rsv(c1, { p_seen_seq: 50 }); check("再要一次還是同一號", r.data?.no === "PN261130005", msg(r));
r = await rsv(c2, { p_seen_seq: 0 }); check("登記表還沒看到也不會重號", r.data?.no === "PN261130006" && r.data.archive === "030", msg(r));
r = await rsv(c1, { p_seen_seq: 6, p_archives: ["029", "030", "031"], p_again: "PN261130005" }); check("撞號可換下一號", r.data?.no === "PN261130007" && r.data.archive === "029", msg(r));
r = await rsv(c1, { p_seen_seq: 6, p_archives: ["029", "030", "031"], p_again: "PN261130005" }); check("同一個換號要求重送不會再跳", r.data?.no === "PN261130007", msg(r));
check("還沒確認前合約沒有編號", sql(`select contract_no is null from contracts where id=${c1}`) === "t");
r = await rsv(next); check("隔天序號從 1 開始、歸檔繼續", r.data?.no === "PN261201001" && r.data.archive === "031", msg(r));
r = await rsv(late, { p_archives: ["029", "030"] }); check("候選流水號都被用掉會擋", bad(r, "用掉"), msg(r));
r = await rsv(late, { p_archives: ["29", "0030"] }); check("補零不同也算同一號", bad(r, "用掉"), msg(r));
// ── 確認 ──
r = await syn(c1, "PN261130005"); check("拿舊號確認被擋", bad(r, "不一致"), msg(r));
r = await syn(c1, null); check("空號確認被擋", bad(r, "不一致"), msg(r));
r = await syn(draft, "PN261130099"); check("沒保留的不能確認", bad(r, "不一致"), msg(r));
r = await syn(c1, "PN261130007", []); check("內容格式不對被擋", bad(r, "格式"), msg(r));
const before = sql(`select rev from contracts where id=${c1}`); j = await jobs();
r = await syn(c1, "PN261130007", j.find(x => x.id === c1).data);
check("確認後正式給號", !r.error && sql(`select contract_no||'/'||archive_no from contracts where id=${c1}`) === "PN261130007/029", msg(r));
check("給號不動版號", sql(`select rev from contracts where id=${c1}`) === before);
check("做完就不在待辦", !(await jobs()).some(x => x.id === c1));
r = await syn(c1, "PN261130007", {}); check("重複確認不會出錯", !r.error, msg(r));
r = await rsv(c1, { p_again: "PN261130007" }); check("給號後不能再換號", !!r.error && sql(`select contract_no from contract_register where contract_id=${c1}`) === "PN261130007", msg(r));
await syn(c1, "PN261130007", sql(`select contract_register_data(c)::text from contracts c where id=${c1}`) && JSON.parse(sql(`select contract_register_data(c)::text from contracts c where id=${c1}`)));
sql(`update contracts set status='待用印' where id=${c1}`); check("狀態變了會回到待辦", (await jobs()).some(x => x.id === c1 && x.done && x.old.status === "簽核中" && x.data.status === "待用印"));
// ── 作廢 ──
sql(`update contracts set status='作廢' where id=${late}`); check("沒取號就作廢的不取號", !(await jobs()).some(x => x.id === late));
sql(`update contracts set status='作廢' where id=${c2}`); check("已保留的作廢仍要寫進登記表", (await jobs()).some(x => x.id === c2));
const c3 = mk("三"); r = await rsv(c3); check("作廢的號不會再用", r.data?.no === "PN261130008" && r.data.archive === "032", msg(r));
// ── 同時搶號 ──
const many = Array.from({ length: 12 }, (_, i) => mk("搶" + i)), got = await Promise.all(many.map(i => rsv(i)));
check("12 份同時取號不重複", new Set(got.map(x => x.data?.no)).size === 12 && new Set(got.map(x => x.data?.archive)).size === 12);
const EG = mk("EG", "簽核中", sql("select id from departments where code='EG'")); r = await rsv(EG, { p_archives: ["1"] }); check("別部門自己的號", r.data?.no === "EG261130001" && r.data.archive === "1", msg(r));
// ── 錯誤回報 ──
const e0 = Number(sql("select count(*) from contract_register_errors"));
await B.rpc("contract_bot_error", { p_id: c3, p_message: "標題對不上" }); const at = sql(`select at from contract_register_errors where contract_id=${c3}`); await B.rpc("contract_bot_error", { p_id: c3, p_message: "標題對不上" });
check("錯誤有記、重複不改時間", Number(sql("select count(*) from contract_register_errors")) === e0 + 1 && sql(`select at from contract_register_errors where contract_id=${c3}`) === at);
check("申請人與管理員看得到錯誤", (await P.from("contract_register_errors").select("*")).data?.length === 1 && (await A.from("contract_register_errors").select("*")).data?.length === 1);
check("無關的人與機器人看不到錯誤", !(await F.from("contract_register_errors").select("*")).data?.length && !(await B.from("contract_register_errors").select("*")).data?.length);
check("登入者不能改錯誤", !!(await A.from("contract_register_errors").delete().eq("contract_id", c3)).error);
await syn(c3, "PN261130008", {}); check("成功後錯誤清掉", Number(sql("select count(*) from contract_register_errors")) === e0);
check("保留表有異動紀錄", Number(sql("select count(*) from audit_log where table_name='contract_register'")) > 0);
sql("delete from contract_bots"); check("移除登記後立刻失效", bad(await B.rpc("contract_bot_jobs"), "權限"));
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
