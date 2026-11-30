#!/usr/bin/env node
// 合約用印第 2A 期測試（只打本機）。先 supabase db reset＋migrate-users --keep-password
import { createClient } from "@supabase/supabase-js";
import { execFileSync } from "node:child_process";
const URL = "http://127.0.0.1:54321", ANON = process.env.LOCAL_ANON_KEY;
if (!ANON) { console.error("請設定 LOCAL_ANON_KEY"); process.exit(1); }
let pass = 0, fail = 0;
const check = (n, ok, x = "") => { ok ? pass++ : fail++; console.log(`${ok ? "✅" : "❌"} ${n}${!ok && x ? " → " + x : ""}`); };
const sql = (q) => execFileSync("docker", ["exec", "supabase_db_mamibuy-invoice", "psql", "-U", "postgres", "-v", "ON_ERROR_STOP=1", "-tAc", q]).toString().trim();
const client = () => createClient(URL, ANON, { auth: { persistSession: false } });
const login = async (e, p) => { const c = client(); const { error } = await c.auth.signInWithPassword({ email: e, password: p }); if (error) throw error; return c; };
const A = await login("admin@test.local", "LocalTest-Admin1"), F = await login("finance@test.local", "LocalTest-Fin123");
const M = await login("manager@test.local", "LocalTest-Mgr123"), C = await login("clerk@test.local", "LocalTest-Clk123");
const P = await login("applicant@test.local", "LocalTest-App123"), N = client();
const id = (n) => Number(sql(`select id from users where name='${n}'`));
const uA = id("測試管理員"), uF = id("測試財務"), uM = id("測試主管"), uC = id("測試行政"), uP = id("測試申請者");
const PN = Number(sql("select id from departments where code='PN'")), EG = Number(sql("select id from departments where code='EG'"));
const ST = Number(sql("select id from companies where short_name='紳太'")), HT = Number(sql("select id from companies where short_name='匯太'")), HH = Number(sql("select id from companies where short_name='和和研'"));
const seal = (co, k) => Number(sql(`select id from seals where company_id=${co} and kind='${k}'`));
const big = seal(ST, "大章"), small = seal(ST, "小章"), hhBig = seal(HH, "大章");
const rpc = (c, f, a) => c.rpc(f, a);
const get = (i) => JSON.parse(sql(`select row_to_json(c) from contracts c where id=${i}`));
const rev = (i) => get(i).rev;
const ok = (r) => !r.error;
const bad = (r, word) => !!r.error && (!word || r.error.message.includes(word));
const msg = (r) => r.error?.message || "沒有被擋";
const sha = (c) => c.repeat(64);
const base = { title: "測試合約", counterparty: "對方公司", starts_on: "2026-12-01", ends_on: "2027-11-30", summary: "摘要", company_ids: [ST], seal_ids: [big, small], kind: "非制式", seal_mode: "紙本", copies: 2, is_final: true, file_name: "a.pdf", file_sha256: sha("a"), marks: [] };
const save = (c, i, d = {}) => rpc(c, "contract_save", { p_id: i, p_rev: i ? rev(i) : null, p: { ...base, ...d } });
const submit = (c, i) => rpc(c, "contract_submit", { p_id: i, p_rev: rev(i) });
const act = (c, i, a = "核准", k = {}, m = null) => rpc(c, "contract_act", { p_id: i, p_rev: rev(i), p_action: a, p_checks: k, p_comment: m });
const stamp = (c, i, s) => rpc(c, "contract_stamp", { p_id: i, p_rev: rev(i), p_seal: s });
const fin = (c, i, a, t = null) => rpc(c, "contract_finish", { p_id: i, p_rev: rev(i), p_action: a, p_text: t });
const make = async (c, d = {}) => { const r = await save(c, null, d); if (r.error) throw new Error(r.error.message); return r.data; };
const go = async (d = {}) => { const i = await make(P, d); const r = await submit(P, i); if (r.error) throw new Error(r.error.message); return i; };
const H = { mode_ok: true, violation: "無" }, FI = { kind: "付款" }, AD = { period_ok: true, violation: "無" }, CH = { violation: "無" };
const seen = async (c, i) => (await c.from("contracts").select("id").eq("id", i)).data?.length === 1;
let no = 0; const assign = (i) => sql(`select contract_assign_no(${i}, 'PN261201${String(++no).padStart(3, "0")}')`);

// 這支只測 2A 的流程；檔案與框位的檢查（2B）在 test-contract3-local.mjs
sql("alter table contracts disable trigger contract_file_guard");
// ── 沒登入、直接改表 ──
for (const t of ["contracts", "contract_steps"]) {
  check(`未登入讀不到 ${t}`, !!(await N.from(t).select("id")).error);
  for (const p of ["INSERT", "UPDATE", "DELETE", "TRUNCATE"]) check(`登入者沒有 ${t} 的 ${p}`, sql(`select has_table_privilege('authenticated','${t}','${p}')`) === "f");
  check(`${t} 開了 RLS`, sql(`select relrowsecurity from pg_class where oid='${t}'::regclass`) === "t");
}
check("未登入不能呼叫任何 contract 函式", sql("select count(*) from pg_proc where pronamespace='public'::regnamespace and proname like 'contract\\_%' and has_function_privilege('anon',oid,'execute')") === "0");
check("登入者不能呼叫內部函式", sql("select count(*) from pg_proc where proname in ('contract_log','contract_lock','contract_assign_no','contract_behalf','contract_has_holder','contract_key') and has_function_privilege('authenticated',oid,'execute')") === "0");
check("admin 也不能自己編號", bad(await rpc(A, "contract_assign_no", { p_id: 1, p_no: "PN261201001" })));
check("service_role 可以編號", sql("select has_function_privilege('service_role','contract_assign_no(bigint,text,text)','execute')") === "t");

// ── 草稿 ──
let r = await save(P, null); check("沒指定部門不能建立", bad(r, "部門"), msg(r));
sql(`insert into user_departments(user_id,dept_id) values (${uP},${PN}),(${uM},${PN}),(${uF},${EG})`);
r = await save(P, null, { title: " " }); check("合約名稱空白被擋", bad(r));
r = await save(P, null, { company_ids: [HT], seal_ids: [] }); check("匯太不能選", bad(r, "用印"), msg(r));
r = await save(P, null, { seal_ids: [hhBig] }); check("選到別家的印章被擋", bad(r, "印章"), msg(r));
r = await save(P, null, { file_sha256: "xyz" }); check("雜湊格式錯被擋", bad(r));
r = await save(P, null, { ends_on: "2026-01-01" }); check("期間顛倒被擋", bad(r));
r = await save(P, null, { copies: 0 }); check("份數 0 被擋", bad(r));
r = await save(P, null, { kind: "亂填" }); check("合約類型亂填被擋", bad(r));
let k = await make(P);
check("草稿本人看得到", await seen(P, k)); check("草稿 admin 看不到", !(await seen(A, k))); check("草稿主管看不到", !(await seen(M, k)));
r = await save(M, k); check("別人不能改草稿", bad(r, "找不到"), msg(r));
r = await rpc(P, "contract_save", { p_id: k, p_rev: 1, p: base }); check("版號舊的不能存", bad(r, "重新整理"), msg(r));
r = await rpc(P, "contract_save", { p_id: k, p_rev: null, p: base }); check("沒帶版號不能存", bad(r, "重新整理"), msg(r));
check("草稿取號被擋", (() => { try { assign(k); return false; } catch { no--; return true; } })());

// ── 送出檢查 ──
r = await submit(P, k); check("沒有保管人不能送出", bad(r, "保管人"), msg(r));
sql(`insert into user_duties(user_id,duty,seal_id) values (${uF},'seal_keeper',${big}),(${uC},'seal_keeper',${small})`);
r = await submit(P, k); check("沒有簽核人不能送出", bad(r, "簽核人"), msg(r));
sql(`insert into user_duties(user_id,duty,dept_id) values (${uM},'dept_head',${PN})`);
sql(`insert into user_duties(user_id,duty) values (${uF},'contract_finance'),(${uC},'contract_admin')`);
r = await submit(P, k); check("非制式沒有董事長不能送出", bad(r, "簽核人"), msg(r));
sql(`insert into user_duties(user_id,duty) values (${uM},'chairman')`);
for (const [n, d, w] of [["沒勾最終版本", { is_final: false }, "最終"], ["沒對象", { counterparty: "" }, "對象"], ["沒期間", { starts_on: "" }, "期間"], ["沒摘要", { summary: " " }, "摘要"], ["沒選章", { seal_ids: [] }, "印章"], ["沒檔案", { file_sha256: "" }, "合約檔"], ["電子", { seal_mode: "電子" }, "電子"], ["兩家只選一家的章", { company_ids: [ST, HH] }, "每家"]]) {
  await save(P, k, d); r = await submit(P, k); check(`${n}不能送出`, bad(r, w), msg(r));
}
await save(P, k);
sql(`update users set active=false where id=${uM}`); r = await submit(P, k); check("簽核人停用不能送出", bad(r, "簽核人"), msg(r)); sql(`update users set active=true where id=${uM}`);
r = await submit(M, k); check("別人不能代送", bad(r));
r = await submit(P, k); check("送出成功", ok(r), msg(r));
check("送出後輪到主管、第 1 輪", get(k).status === "簽核中" && get(k).step === "dept_head" && get(k).round === 1);
check("非制式四關", get(k).route.join() === "dept_head,contract_finance,contract_admin,chairman");
r = await submit(P, k); check("不能重複送出", bad(r)); r = await save(P, k); check("簽核中不能改", bad(r, "草稿"), msg(r));

// ── 看得到誰 ──
check("主管看得到", await seen(M, k)); check("還沒輪到的財會看不到", !(await seen(F, k)));
check("管理部全部看得到", await seen(C, k)); check("admin 看得到", await seen(A, k));

// ── 簽核 ──
r = await act(F, k); check("沒輪到不能簽", bad(r)); r = await act(A, k, "核准", H); check("admin 沒職務不能簽", bad(r, "輪到"), msg(r));
r = await act(P, k, "核准", H); check("申請人沒職務不能簽", bad(r, "輪到"), msg(r));
r = await act(M, k, "核准", { violation: "無" }); check("主管沒確認用印方式被擋", bad(r, "用印方式"), msg(r));
r = await act(M, k, "核准", { mode_ok: true }); check("主管沒填違約條款被擋", bad(r, "違約"), msg(r));
r = await act(M, k, "核准", null); check("checks 給 null 不會放行", bad(r)); r = await act(M, k, null, H); check("動作給 null 不會放行", bad(r));
r = await act(M, k, "亂填", H); check("動作亂填被擋", bad(r));
const old = rev(k);
r = await act(M, k, "核准", H); check("主管核准", ok(r) && get(k).step === "contract_finance", msg(r));
r = await rpc(M, "contract_act", { p_id: k, p_rev: old, p_action: "核准", p_checks: H, p_comment: null }); check("同一版號按第二次被擋", bad(r, "重新整理"), msg(r));
check("簽過的主管還看得到", await seen(M, k)); check("輪到財會就看得到", await seen(F, k));
r = await act(F, k, "核准", {}); check("財會沒選被擋", bad(r, "略"), msg(r));
r = await act(F, k, "核准", FI); check("財會核准", ok(r), msg(r));
r = await act(C, k, "核准", { violation: "無" }); check("管理部沒確認期間被擋", bad(r, "期間"), msg(r));
r = await act(C, k, "核准", AD); check("管理部核准", ok(r), msg(r));
r = await act(M, k, "核准", {}); check("董事長沒選被擋", bad(r, "違約"), msg(r));
r = await act(M, k, "核准", CH); check("董事長核准 → 待用印", ok(r) && get(k).status === "待用印", msg(r));
check("四關各留一筆", sql(`select count(*) from contract_steps where contract_id=${k} and action='核准'`) === "4");

// ── 用印到簽收 ──
r = await stamp(F, k, big); check("沒編號不能用印", bad(r, "編號"), msg(r));
for (const n of ["EG261201001", "PN26120101", "PN2612010011", ""]) check(`編號格式「${n}」被擋`, (() => { try { sql(`select contract_assign_no(${k},'${n}')`); return false; } catch { return true; } })());
const before = rev(k); assign(k); check("編號寫入、不動版號", get(k).contract_no === "PN261201001" && rev(k) === before);
check("同號重送沒事", (() => { try { sql(`select contract_assign_no(${k},'PN261201001')`); return true; } catch { return false; } })());
check("編號不能改", (() => { try { sql(`select contract_assign_no(${k},'PN261201999')`); return false; } catch { return true; } })());
r = await stamp(C, k, big); check("不是這顆章的保管人不能蓋", bad(r, "保管人"), msg(r)); r = await stamp(F, k, hhBig); check("沒用到的章不能蓋", bad(r, "沒有用到"), msg(r));
r = await stamp(F, k, null); check("章給 null 不會放行", bad(r));
r = await stamp(F, k, big); check("蓋第一顆，還在待用印", ok(r) && get(k).status === "待用印", msg(r));
r = await stamp(F, k, big); check("同一顆不能蓋兩次", bad(r, "蓋過"), msg(r));
r = await fin(C, k, "作廢", "x"); check("蓋過章不能作廢", bad(r, "蓋過"), msg(r)); r = await act(C, k, "退回", {}, "x"); check("蓋過章不能退回", bad(r, "蓋過"), msg(r));
r = await stamp(C, k, small); check("蓋完 → 待廠商用印", ok(r) && get(k).status === "待廠商用印", msg(r));
r = await fin(C, k, "歸檔", "A櫃"); check("廠商沒回不能歸檔", bad(r)); r = await fin(M, k, "廠商已用印"); check("無關的人不能按廠商已用印", bad(r));
r = await fin(P, k, "廠商已用印"); check("申請人按廠商已用印", ok(r) && get(k).status === "待歸檔", msg(r));
r = await fin(P, k, "歸檔", "x"); check("申請人不能歸檔", bad(r, "管理部"), msg(r)); r = await fin(C, k, "歸檔", " "); check("沒填位置不能歸檔", bad(r, "位置"), msg(r));
r = await fin(C, k, "歸檔", "A櫃3層"); check("管理部歸檔", ok(r) && get(k).location === "A櫃3層", msg(r));
r = await fin(C, k, "簽收"); check("別人不能簽收", bad(r)); r = await fin(P, k, "簽收"); check("申請人簽收", ok(r) && get(k).status === "已簽收", msg(r));
for (const a of ["作廢", "歸檔", "簽收", null]) { r = await fin(C, k, a, "x"); check(`簽收後不能再「${a}」`, bad(r)); }

// ── 退回 ──
k = await go(); await act(M, k, "核准", H);
r = await act(F, k, "退回", {}, " "); check("退回沒寫原因被擋", bad(r, "原因"), msg(r));
r = await act(F, k, "退回", {}, "改摘要"); check("財會退回", ok(r) && get(k).status === "退回" && get(k).step === "contract_finance", msg(r));
r = await submit(P, k); check("退回後要重新確認最終版本", bad(r, "最終"), msg(r));
await save(P, k, { title: "改名", summary: "改摘要" }); r = await submit(P, k);
check("只改名稱、摘要 → 回到財會、同一輪", ok(r) && get(k).step === "contract_finance" && get(k).round === 1, msg(r));
for (const [n, d] of [["換檔", { file_sha256: sha("b") }], ["改框位", { marks: [{ page: 1, seal_id: big, x_mm: 1, y_mm: 1 }] }], ["改對象", { counterparty: "別家" }], ["改期間", { ends_on: "2028-01-01" }], ["改印章", { seal_ids: [big] }], ["改份數", { copies: 3 }], ["改對方先用印", { vendor_signed: true }]]) {
  k = await go(); await act(M, k, "核准", H); await act(F, k, "退回", {}, "x"); await save(P, k, d); r = await submit(P, k);
  check(`${n} → 從主管重跑、第 2 輪`, ok(r) && get(k).step === "dept_head" && get(k).round === 2, msg(r));
}
k = await go(); await act(M, k, "核准", H); await act(F, k, "退回", {}, "x"); await save(P, k, { file_sha256: sha("b") }); await save(P, k, {}); r = await submit(P, k);
check("換檔又換回原檔 → 不用重跑", ok(r) && get(k).step === "contract_finance", msg(r));
k = await go(); await act(M, k, "退回", {}, "x"); r = await fin(P, k, "作廢", "不簽了"); check("退回後申請人可作廢", ok(r) && get(k).status === "作廢", msg(r));
r = await save(P, k); check("作廢後不能改", bad(r)); r = await submit(P, k); check("作廢後不能送", bad(r));
k = await go(); r = await fin(P, k, "作廢", "x"); check("簽核中申請人不能作廢", bad(r)); r = await fin(C, k, "作廢", ""); check("作廢沒寫原因被擋", bad(r, "原因"), msg(r)); r = await fin(C, k, "作廢", "x"); check("簽核中管理部可作廢", ok(r), msg(r));

// ── 律師 ──
k = await go(); r = await act(M, k, "送律師"); check("送律師", ok(r) && get(k).status === "律師審閱中", msg(r));
r = await act(M, k, "送律師"); check("不能重複送律師", bad(r)); r = await act(M, k, "核准", H); check("沒填發還日期被擋", bad(r, "律師"), msg(r));
r = await act(M, k, "核准", { ...H, lawyer_back: "2026-12-05" }); check("填發還日期後核准", ok(r) && get(k).step === "contract_finance" && get(k).status === "簽核中", msg(r));
r = await act(F, k, "送律師"); check("財會不能送律師", bad(r, "部門主管"), msg(r));

// ── 制式 ──
k = await go({ kind: "制式", vendor_signed: true }); check("制式預設兩關", get(k).route.join() === "dept_head,contract_admin");
await act(M, k, "核准", { mode_ok: true }); check("制式主管後直接到管理部", get(k).step === "contract_admin");
r = await act(C, k, "核准", { period_ok: true }); check("制式管理部核准 → 待用印", ok(r) && get(k).status === "待用印", msg(r));
r = await act(M, k, "退回", {}, "x"); check("不是保管人不能在用印關退回", bad(r, "保管人"), msg(r));
r = await act(F, k, "退回", {}, "章蓋不下"); check("保管人可在蓋章前退回", ok(r) && get(k).status === "退回", msg(r));
await save(P, k, { kind: "制式", vendor_signed: true, summary: "改" }); r = await submit(P, k); check("只改摘要 → 回到待用印", ok(r) && get(k).status === "待用印", msg(r));
assign(k); await stamp(F, k, big); r = await stamp(C, k, small); check("對方已先用印 → 直接待歸檔", ok(r) && get(k).status === "待歸檔", msg(r));
k = await go({ kind: "制式" }); await act(M, k, "核准", { mode_ok: true, send_finance: true, send_chairman: true });
check("制式主管勾選加送財會、董事長", get(k).route.join() === "dept_head,contract_finance,contract_admin,chairman" && get(k).step === "contract_finance");

// ── 代理、自己簽自己 ──
const day = (n) => new Date(Date.now() + 8 * 36e5 + n * 864e5).toISOString().slice(0, 10);
sql(`insert into duty_delegates(duty_id,delegate_id,starts_on,ends_on) select id,${uA},'${day(0)}','${day(0)}' from user_duties where duty='dept_head' and dept_id=${PN}`);
k = await go(); r = await act(A, k, "核准", H); check("代理人可簽", ok(r), msg(r));
check("紀錄代理誰", sql(`select actor_id||'/'||behalf_id from contract_steps where contract_id=${k} and action='核准'`) === `${uA}/${uM}`);
sql(`delete from duty_delegates`);
k = await make(M); await submit(M, k); r = await act(M, k, "核准", H); check("申請人可簽自己的", ok(r), msg(r));
check("自己簽有標記、沒有代理", sql(`select is_self||'/'||coalesce(behalf_id::text,'-') from contract_steps where contract_id=${k} and action='核准'`) === "true/-");
check("別人簽沒有標記", sql(`select count(*) from contract_steps where is_self and actor_id <> (select applicant_id from contracts c where c.id=contract_id)`) === "0");
sql(`insert into user_duties(user_id,duty) values (${uA},'contract_finance')`);
r = await act(A, k, "核准", FI); check("同職務任一人簽就過", ok(r) && get(k).step === "contract_admin", msg(r));
// 每關各簽一次：同一人連任下一關，不會被自動略過
sql(`insert into user_duties(user_id,duty) values (${uC},'chairman')`);
r = await act(C, k, "核准", AD); check("同一人連任，仍停在下一關等他簽", ok(r) && get(k).step === "chairman" && get(k).status === "簽核中", msg(r));
// 別部門主管
sql(`insert into user_duties(user_id,duty,dept_id) values (${uA},'dept_head',${EG})`);
k = await go(); r = await act(A, k, "核准", H); check("別部門的主管不能簽", bad(r, "輪到"), msg(r));

// ── 待辦與人名 ──
const todo = async (c) => (await c.rpc("contract_todo")).data;
check("主管待辦有這份", (await todo(M)).some(x => x.contract_id === k && x.task === "sign"));
check("別部門主管待辦沒有", !(await todo(A)).some(x => x.contract_id === k));
check("申請人沒有待辦", (await todo(P)).length === 0);
const N0 = await make(F); check("人名只給看得到的合約", (await F.rpc("contract_people")).data.some(x => x.id === uF) && !(await F.rpc("contract_people")).data.some(x => x.id === id("無密碼者")) && !((await N.rpc("contract_people")).data?.length));
check("別人的草稿紀錄讀不到", !(await seen(P, N0)));
const vis = new Set((await F.from("contracts").select("id")).data.map(x => x.id));
check("簽核紀錄只看得到看得到的合約", (await F.from("contract_steps").select("contract_id")).data.every(x => vis.has(x.contract_id)));
sql(`update users set active=false where id=${uM}`);
check("停用帳號讀不到", !((await M.from("contracts").select("id")).data?.length)); r = await act(M, k, "核准", H); check("停用帳號不能簽", bad(r));
check("停用帳號沒有待辦", !((await todo(M))?.length)); sql(`update users set active=true where id=${uM}`);
// 兩個人同時簽同一關：只有一個成功
k = await go(); await act(M, k, "核准", H); const v = rev(k);
const two = await Promise.all([F, A].map(c => rpc(c, "contract_act", { p_id: k, p_rev: v, p_action: "核准", p_checks: FI, p_comment: null })));
check("兩位財會同時簽，只有一個成功", two.filter(ok).length === 1);
check("異動有紀錄與操作人", sql("select count(distinct table_name) from audit_log where table_name in ('contracts','contract_steps') and actor_name is not null") === "2");
check("核准都有對應異動", sql("select count(*) from contract_steps where action='核准' and actor_id is null") === "0");
sql("alter table contracts enable trigger contract_file_guard");
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
