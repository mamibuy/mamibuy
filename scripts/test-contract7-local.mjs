#!/usr/bin/env node
// 電子用印（只打本機）。先 supabase db reset＋migrate-users --keep-password
import { createClient } from "@supabase/supabase-js"; import { execFileSync } from "node:child_process";
const URL = "http://127.0.0.1:54321", ANON = process.env.LOCAL_ANON_KEY; if (!ANON) { console.error("請設定 LOCAL_ANON_KEY"); process.exit(1); }
let pass = 0, fail = 0; const check = (n, ok, x = "") => { ok ? pass++ : fail++; console.log(`${ok ? "✅" : "❌"} ${n}${!ok && x ? " → " + x : ""}`); };
const sql = (q) => execFileSync("docker", ["exec", "supabase_db_mamibuy-invoice", "psql", "-U", "postgres", "-v", "ON_ERROR_STOP=1", "-tAc", q]).toString().trim();
const client = () => createClient(URL, ANON, { auth: { persistSession: false } }); const login = async (e, p) => { const c = client(); const { error } = await c.auth.signInWithPassword({ email: e, password: p }); if (error) throw error; return c; };
const A = await login("admin@test.local", "LocalTest-Admin1"), M = await login("manager@test.local", "LocalTest-Mgr123"), P = await login("applicant@test.local", "LocalTest-App123");
const uid = (n) => Number(sql(`select id from users where name='${n}'`)), uA = uid("測試管理員"), uM = uid("測試主管"), uP = uid("測試申請者");
const PN = Number(sql("select id from departments where code='PN'")), co = (n) => Number(sql(`select id from companies where short_name='${n}'`)), ST = co("紳太"), HH = co("和和研");
const seal = (c, k) => Number(sql(`select id from seals where company_id=${c} and kind='${k}'`)), b1 = seal(ST, "大章"), s1 = seal(ST, "小章"), b2 = seal(HH, "大章");
sql(`update seals set width_mm=27.6,height_mm=27.9 where id=${b1}; update seals set width_mm=15.6,height_mm=15.8 where id=${s1}; update seals set width_mm=24.5,height_mm=24.6 where id=${b2}`);
sql(`insert into user_duties(user_id,duty,dept_id) values (${uM},'dept_head',${PN}); insert into user_duties(user_id,duty) select ${uA},x from unnest(array['contract_finance','contract_admin','chairman']) x; insert into user_duties(user_id,duty,seal_id) select ${uA},'seal_keeper',id from seals`);
const V = { w: 210, h: 297 }, L = { w: 297, h: 210 }, file = (ch, pages) => sql(`insert into contract_files(sha256,uploader_id,bytes,pages) values ('${ch.repeat(64)}',${uP},9,'${JSON.stringify(pages)}')`);
file("a", [V, V, V]); file("b", [V]); file("c", [V, L]);
const mk = (id) => ({ page: 1, seal_id: id, x_mm: 60, y_mm: 60, rotate: 0 }), get = (i) => JSON.parse(sql(`select row_to_json(c) from contracts c where id=${i}`)), msg = (r) => r.error?.message || "沒有被擋", bad = (r, w) => !!r.error && r.error.message.includes(w);
const base = { title: "t", dept_id: PN, counterparty: "c", starts_on: "2026-12-01", ends_on: "2027-11-30", summary: "s", company_ids: [ST], seal_ids: [b1], kind: "非制式", seal_mode: "紙本", copies: 1, is_final: true, file_name: "a.pdf", file_sha256: "a".repeat(64), marks: [mk(b1)] };
const save = (i, d = {}, c = P) => c.rpc("contract_save", { p_id: i, p_rev: i ? get(i).rev : null, p: { ...base, ...d } }), submit = (i, c = P) => c.rpc("contract_submit", { p_id: i, p_rev: get(i).rev });
const act = (c, i, a, k = {}, m = null) => c.rpc("contract_act", { p_id: i, p_rev: get(i).rev, p_action: a, p_checks: k, p_comment: m });
const trySend = async (d) => { const r = await save(null, d); if (r.error) return r; const z = await submit(r.data); z.id = r.data; return z; };
const H = { mode_ok: true, violation: "無" };
const { data: bu } = await createClient(URL, process.env.LOCAL_SERVICE_KEY, { auth: { persistSession: false } }).auth.admin.createUser({ email: "bot7@test.local", password: "LocalTest-Bot777", email_confirm: true });
sql(`insert into contract_bots values ('${bu.user.id}','t')`); const B = await login("bot7@test.local", "LocalTest-Bot777"), K = await login("finance@test.local", "LocalTest-Fin123"), C = await login("clerk@test.local", "LocalTest-Clk123"), N = client();
const uK = uid("測試財務"), uC = uid("測試行政"); sql(`delete from user_duties where duty='seal_keeper'; insert into user_duties(user_id,duty,seal_id) select ${uK},'seal_keeper',id from seals`);
const set = (x) => sql(`update contract_estamp_settings set ${x}`), on = () => set(`enabled=true,two_people=true,company_ids=array[${ST}],kinds=array['制式','非制式']`);
const J = { mode: "甲", type: "法人", name: "對方", email: "", marks: [{ page: 1, kind: "大章", x_mm: 100, y_mm: 100, rotate: 0 }] }, E = { party: J, seal_mode: "電子", seal_ids: [b1, s1], marks: [mk(b1), mk(s1)] }, stamp = (c, i, s, r) => c.rpc("contract_estamp", { p_id: i, p_rev: r ?? get(i).rev, p_seal: s });
const bot = (f, a = {}) => B.rpc(f, a), row = (i) => JSON.parse(sql(`select row_to_json(e) from contract_estamps e where contract_id=${i}`) || "null"); let num = 100;
const ready = async (d = {}, no = true) => { const z = await trySend({ ...E, ...d }); if (z.error) throw new Error(z.error.message); for (const [c, k] of [[M, H], [A, { kind: "付款" }], [A, { period_ok: true, violation: "無" }], [A, { violation: "無" }]]) { const q = await act(c, z.id, "核准", k); if (q.error) throw new Error(q.error.message); } if (no) sql(`select contract_assign_no(${z.id},'PN261201${num++}')`); return z.id; };

let r = await trySend(E); check("預設關閉：不能選電子", bad(r, "不能用電子用印"), msg(r)); check("預設值", sql("select enabled||'/'||two_people||'/'||cardinality(company_ids) from contract_estamp_settings") === "false/true/0");
set(`enabled=true`); r = await trySend(E); check("只開總開關、沒選公司：不行", bad(r, "不能用電子"), msg(r));
set(`company_ids=array[${HH}],kinds=array['非制式']`); r = await trySend(E); check("公司沒開放：不行", bad(r, "不能用電子"), msg(r));
set(`company_ids=array[${ST}],kinds=array['制式']`); r = await trySend(E); check("類型沒開放：不行", bad(r, "不能用電子"), msg(r));
on(); r = await trySend({ ...E, company_ids: [ST, HH], seal_ids: [b1, b2], marks: [mk(b1), mk(b2)] }); check("其中一家沒開放：不行", bad(r, "不能用電子"), msg(r));
r = await trySend({}); check("紙本照常", !r.error, msg(r));
let i = await ready(); check("電子走到待用印", get(i).status === "待用印");
r = await A.rpc("contract_stamp", { p_id: i, p_rev: get(i).rev, p_seal: b1 }); check("紙本用印不能蓋電子合約", !!r.error);
r = await stamp(A, i, b1); check("不是保管人不能按", bad(r, "保管人"), msg(r)); r = await stamp(P, i, b1); check("申請人不能按", !!r.error); r = await stamp(C, i, b1); check("看不到的人不能按", bad(r, "找不到"), msg(r)); r = await stamp(N, i, b1); check("沒登入不能按", !!r.error); r = await stamp(B, i, b1); check("機器人不能按", !!r.error);
r = await stamp(K, i, b2); check("沒申請的章不能按", bad(r, "沒有用到"), msg(r)); r = await stamp(K, i, b1, 1); check("版號不對不能按", bad(r, "更新"), msg(r));
// 密碼重驗：直接改登入憑證內容測
const as = (amr) => { const a = sql(`select auth_id from users where id=${uK}`); try { return sql(`begin; set local role authenticated; select set_config('request.jwt.claims', '${JSON.stringify({ sub: a, role: "authenticated", ...(amr === undefined ? {} : { amr }) })}', true); select 'ret='||contract_estamp(${i}, ${get(i).rev}, ${b1}); rollback`); } catch (e) { return String(e.stderr || e.message); } }, now = Math.floor(Date.now() / 1000);
for (const [n, a] of [["沒有驗證紀錄", undefined], ["空的", []], ["4 分鐘前", [{ method: "password", timestamp: now - 240 }]], ["剛剛但不是密碼", [{ method: "otp", timestamp: now }]], ["未來的時間", [{ method: "password", timestamp: now + 600 }]], ["亂填", [{ method: "password", timestamp: "abc" }]], ["不是陣列", "password"], ["負數", [{ method: "password", timestamp: "-1" }]]]) check(`密碼重驗：${n}會擋`, as(a).includes("重新輸入密碼"), as(a).slice(0, 200));
check("密碼重驗：1 分鐘前可以", as([{ method: "password", timestamp: now - 60 }]).includes("ret=false"));
{ const c = await login("finance@test.local", "LocalTest-Fin123"), ts = async () => JSON.parse(Buffer.from((await c.auth.getSession()).data.session.access_token.split(".")[1], "base64url")).amr.find(x => x.method === "password").timestamp, t1 = await ts(); await new Promise(z => setTimeout(z, 2500)); await c.auth.refreshSession(); check("換發憑證不會延長密碼時效", await ts() === t1, `${t1} → ${await ts()}`); }
for (const [n, f, a] of [["工作清單", "contract_bot_estamp_jobs", {}], ["登記結果", "contract_bot_estamped", { p_id: i, p_code: "0".repeat(32), p_source: "a".repeat(64), p_sha: "c".repeat(64), p_bytes: 9 }], ["錯誤", "contract_bot_estamp_error", { p_id: i, p_message: "x" }], ["查驗", "contract_bot_verify", { p_code: "0".repeat(32) }]]) for (const [w, c] of [["管理員", A], ["保管人", K], ["未登入", N]]) { const q = await c.rpc(f, a); check(`${n}：${w}不能呼叫`, !!q.error); }
for (const f of ["contract_fresh_password", "contract_estamp_allowed", "contract_estamps_lock"]) { const q = await A.rpc(f, {}); check(`${f} 前端呼叫不到`, !!q.error); }
set("enabled=false"); r = await stamp(K, i, b1); check("簽核後關閉：不能用印", bad(r, "已關閉"), msg(r)); on();
r = await stamp(K, i, b1); check("按第一顆：還沒完成", !r.error && r.data === false, msg(r)); check("還沒進套印", row(i) === null && (await bot("contract_bot_estamp_jobs")).data.length === 0);
r = await stamp(K, i, b1); check("同一顆不能按兩次", bad(r, "已經按過"), msg(r)); r = await act(K, i, "退回", {}, "x"); check("按過不能退回", !!r.error); r = await A.rpc("contract_finish", { p_id: i, p_rev: get(i).rev, p_action: "作廢", p_text: "x" }); check("按過不能作廢", !!r.error);
r = await bot("contract_bot_estamped", { p_id: i, p_code: "0".repeat(32), p_source: "a".repeat(64), p_sha: "c".repeat(64), p_bytes: 9 }); check("還沒全按，機器人不能登記", !!r.error);
r = await stamp(K, i, s1); check("按最後一顆：完成", !r.error && r.data === true, msg(r)); const e = row(i); check("登記查驗碼與原檔指紋", /^[0-9a-f]{32}$/.test(e.code) && e.source_sha === "a".repeat(64) && e.sha256 === null); check("狀態還是待用印", get(i).status === "待用印");
check("紀錄寫電子、有人名", sql(`select count(*) from contract_steps where contract_id=${i} and action='用印' and actor_id=${uK} and checks->>'method'='電子'`) === "2");
let jobs = (await bot("contract_bot_estamp_jobs")).data; check("套印清單有這份、內容齊全", jobs.length === 1 && jobs[0].c.id === i && jobs[0].steps.length >= 7 && jobs[0].people.length >= 4 && jobs[0].seals.length === 4, JSON.stringify(jobs).slice(0, 200)); check("清單不含密碼與 Email", !/@test|password/i.test(JSON.stringify(jobs)));
set("enabled=false"); check("關閉後清單是空的", (await bot("contract_bot_estamp_jobs")).data.length === 0); on();
const done = (d = {}) => bot("contract_bot_estamped", { p_id: i, p_code: e.code, p_source: "a".repeat(64), p_sha: "c".repeat(64), p_bytes: 9, ...d });
for (const [n, d] of [["查驗碼不對", { p_code: "0".repeat(32) }], ["原檔不對", { p_source: "b".repeat(64) }], ["結果等於原檔", { p_sha: "a".repeat(64) }], ["指紋格式不對", { p_sha: "xyz" }], ["指紋空的", { p_sha: null }], ["大小空的", { p_bytes: null }]]) { r = await done(d); check(`登記：${n}會擋`, !!r.error && row(i).sha256 === null); }
check("還沒完成查不到", (await bot("contract_bot_verify", { p_code: e.code })).data === null); await bot("contract_bot_estamp_error", { p_id: i, p_message: "壞了" }); check("錯誤有記", row(i).error === "壞了");
r = await done(); check("登記成功", !r.error, msg(r)); check("到待廠商用印、錯誤清掉", get(i).status === "待廠商用印" && get(i).step === null && row(i).error === null && !!row(i).done_at);
r = await done({ p_sha: "d".repeat(64) }); check("不能再登記一次", !!r.error && row(i).sha256 === "c".repeat(64)); for (const [n, q] of [["改指紋", `update contract_estamps set sha256='${"d".repeat(64)}' where contract_id=${i}`], ["刪除", `delete from contract_estamps where contract_id=${i}`]]) { let t = ""; try { sql(q); } catch (x) { t = String(x.stderr || x.message); } check(`鎖定：連資料庫管理員直接${n}都擋`, t.includes("不能更改")); }
const v = (await bot("contract_bot_verify", { p_code: e.code })).data; check("查驗只給四樣", Object.keys(v).sort().join() === "at,company,no,sha256" && v.sha256 === "c".repeat(64)); check("查驗碼亂猜查不到", (await bot("contract_bot_verify", { p_code: "f".repeat(32) })).data === null);
const sh = async (c) => (await c.rpc("contract_estamp_sha", { p_id: i })).data; check("申請人、保管人、管理員拿得到蓋好的檔", (await Promise.all([P, K, A].map(sh))).every(x => x === "c".repeat(64))); check("沒關係的人、沒登入拿不到", !(await sh(C)) && !(await sh(N))); check("機器人讀不到業務表", !(await B.from("contract_estamps").select("*")).data?.length);
check("沒關係的人看不到進度", (await C.from("contract_estamps").select("*")).data.length === 0); for (const c of [A, K, P]) check("前端不能改進度表", !!(await c.from("contract_estamps").update({ error: "x" }).eq("contract_id", i)).error);
check("異動紀錄有", Number(sql(`select count(*) from audit_log where table_name='contract_estamps'`)) >= 2);
// 對方先用印
i = await ready({ party: { mode: "乙" }, vendor_signed: true, seal_ids: [b1], marks: [mk(b1)] }); await stamp(K, i, b1); r = await bot("contract_bot_estamped", { p_id: i, p_code: row(i).code, p_source: "a".repeat(64), p_sha: "e".repeat(64), p_bytes: 9 }); check("對方先用印：到待歸檔", !r.error && get(i).status === "待歸檔", msg(r));
i = await ready({ seal_ids: [b1], marks: [mk(b1)] }, false); r = await stamp(K, i, b1); check("沒編號不能用印", bad(r, "編號"), msg(r));
// 兩個人
sql(`update user_duties set user_id=${uA} where duty='seal_keeper'`); i = await ready({ seal_ids: [b1], marks: [mk(b1)] }); r = await stamp(A, i, b1); check("核准過的人不能用印", bad(r, "另一個人"), msg(r));
sql(`insert into duty_delegates(duty_id,delegate_id,starts_on,ends_on) select id,${uC},current_date-1,current_date+1 from user_duties where seal_id=${b1}`); r = await stamp(C, i, b1); check("代理核准過的人用印也不行", bad(r, "另一個人"), msg(r));
set("two_people=false"); r = await stamp(A, i, b1); check("關掉兩人規則才可以", !r.error && r.data === true, msg(r)); on();
sql(`delete from duty_delegates; update user_duties set user_id=${uP} where duty='seal_keeper'`); i = await ready({ seal_ids: [b1], marks: [mk(b1)] }); r = await stamp(P, i, b1); check("申請人就是保管人：不行", bad(r, "另一個人"), msg(r));
sql(`update user_duties set user_id=${uK} where duty='seal_keeper'; insert into duty_delegates(duty_id,delegate_id,starts_on,ends_on) select id,${uM},current_date-1,current_date+1 from user_duties where seal_id=${b1}`); r = await stamp(M, i, b1); check("核准過的主管代理保管人：不行", bad(r, "另一個人"), msg(r));
sql(`delete from duty_delegates; insert into duty_delegates(duty_id,delegate_id,starts_on,ends_on) select id,${uC},current_date-1,current_date+1 from user_duties where seal_id=${b1}`); r = await stamp(C, i, b1); check("沒參與的代理人可以，紀錄寫代理誰", !r.error && sql(`select behalf_id from contract_steps where contract_id=${i} and action='用印'`) === String(uK), msg(r));
// 保管人的核准關由代理人代簽 → 保管人本人也不能用印
sql(`delete from duty_delegates; update user_duties set user_id=${uK} where duty='chairman'; insert into duty_delegates(duty_id,delegate_id,starts_on,ends_on) select id,${uC},current_date-1,current_date+1 from user_duties where duty='chairman'`);
{ const z = await trySend({ ...E, seal_ids: [b1], marks: [mk(b1)] }); for (const [c, k] of [[M, H], [A, { kind: "付款" }], [A, { period_ok: true, violation: "無" }], [C, { violation: "無" }]]) { const q = await act(c, z.id, "核准", k); if (q.error) throw new Error(q.error.message); } sql(`select contract_assign_no(${z.id},'PN261201${num++}')`); const q = await stamp(K, z.id, b1); check("代理人替保管人核准過：保管人不能用印", bad(q, "另一個人"), msg(q)); }
// 開關權限
for (const [n, c] of [["財務", K], ["主管", M], ["申請人", P]]) { const q = await c.from("contract_estamp_settings").update({ enabled: false }).eq("id", 1).select(); check(`${n}不能改開關`, !q.data?.length && sql("select enabled from contract_estamp_settings") === "t"); check(`${n}看得到開關`, (await c.from("contract_estamp_settings").select("*")).data.length === 1); }
r = await A.from("contract_estamp_settings").update({ enabled: false }).eq("id", 1).select(); check("管理員能關", !r.error && r.data.length === 1, msg(r)); check("開關有異動紀錄與操作人", Number(sql(`select count(*) from audit_log where table_name='contract_estamp_settings'`)) >= 1); check("不能新增刪除開關", !!(await A.from("contract_estamp_settings").insert({ id: 2 })).error && !!(await A.from("contract_estamp_settings").delete().eq("id", 1)).error); check("未登入看不到開關", !(await N.from("contract_estamp_settings").select("*")).data?.length); check("機器人看不到開關", !(await B.from("contract_estamp_settings").select("*")).data?.length);
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
