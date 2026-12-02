#!/usr/bin/env node
// 騎縫章（只打本機）。先 supabase db reset＋migrate-users --keep-password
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
let r = await trySend({}); check("沒帶騎縫照常送出", !r.error && JSON.stringify(get(r.id).seams) === "[]", msg(r));
r = await trySend({ seams: [{ seal_id: b1, y_mm: 105 }] }); check("一家騎縫送得出去", !r.error, msg(r));
const two = { company_ids: [ST, HH], seal_ids: [b1, b2], marks: [mk(b1), mk(b2)] };
r = await trySend({ ...two, seams: [{ seal_id: b1, y_mm: 105 }, { seal_id: b2, y_mm: 140 }] }); check("兩家騎縫送得出去", !r.error, msg(r));
const no = async (n, d, w) => { const z = await trySend(d); check(n, bad(z, w), msg(z)); if (z.id) check(n + "：還是草稿", get(z.id).status === "草稿"); };
await no("兩家重疊會擋", { ...two, seams: [{ seal_id: b1, y_mm: 105 }, { seal_id: b2, y_mm: 120 }] }, "重疊");
await no("同一顆兩次會擋", { seams: [{ seal_id: b1, y_mm: 60 }, { seal_id: b1, y_mm: 200 }] }, "重疊");
r = await trySend({ ...two, seams: [{ seal_id: b1, y_mm: 100 }, { seal_id: b2, y_mm: 126.25 }] }); check("剛好相接可以", !r.error, msg(r));
await no("只有一頁會擋", { file_sha256: "b".repeat(64), seams: [{ seal_id: b1, y_mm: 105 }] }, "只有一頁");
await no("小章會擋", { seal_ids: [b1, s1], marks: [mk(b1), mk(s1)], seams: [{ seal_id: s1, y_mm: 105 }] }, "只能用大章");
await no("沒申請的章會擋", { seams: [{ seal_id: b2, y_mm: 105 }] }, "沒有申請");
await no("不存在的章會擋", { seams: [{ seal_id: 99999, y_mm: 105 }] }, "沒有申請");
for (const y of [13.9, 283.1, -5, 1e9]) await no(`超出頁面 ${y}`, { seams: [{ seal_id: b1, y_mm: y }] }, "超出頁面");
for (const y of [13.95, 283.05]) { r = await trySend({ seams: [{ seal_id: b1, y_mm: y }] }); check(`剛好貼邊 ${y} 可以`, !r.error, msg(r)); }
await no("混到橫式頁放不下會擋", { file_sha256: "c".repeat(64), seams: [{ seal_id: b1, y_mm: 200 }] }, "超出頁面");
for (const [n, x] of [["字串", ["x"]], ["沒有 y", [{ seal_id: b1 }]], ["y 是字串", [{ seal_id: b1, y_mm: "105" }]], ["y 是 null", [{ seal_id: b1, y_mm: null }]], ["編號是小數", [{ seal_id: 1.5, y_mm: 105 }]], ["巢狀", [[1]]]]) await no(`格式不對：${n}`, { seams: x }, "格式不對");
await no("太多筆", { seams: Array.from({ length: 11 }, () => ({ seal_id: b1, y_mm: 105 })) }, "太多");
r = await save(null, { seams: { a: 1 } }); check("不是陣列存不進去", !!r.error);
sql(`update seals set width_mm=null,height_mm=null where id=${b1}`); await no("大章沒尺寸會擋", { seams: [{ seal_id: b1, y_mm: 105 }] }, "尺寸"); sql(`update seals set width_mm=27.6,height_mm=27.9 where id=${b1}`);
// 退回後
const H = { mode_ok: true, violation: "無" };
const back = async (d) => { const z = await trySend(d); await act(M, z.id, "核准", H); await act(A, z.id, "核准", { kind: "付款" }); const q = await act(A, z.id, "退回", {}, "改"); if (q.error) throw new Error(q.error.message); return z.id; };
let i = await back({ seams: [{ seal_id: b1, y_mm: 105 }] }); check("退在管理部", get(i).step === "contract_admin");
await save(i, { title: "改名", seams: [{ seal_id: b1, y_mm: 105 }] }); r = await submit(i); check("只改名稱：回管理部", !r.error && get(i).step === "contract_admin", msg(r));
i = await back({ seams: [{ seal_id: b1, y_mm: 105 }] }); await save(i, { seams: [{ seal_id: b1, y_mm: 120 }] }); r = await submit(i); check("改騎縫高度：從主管重簽", !r.error && get(i).step === "dept_head", msg(r));
i = await back({ seams: [{ seal_id: b1, y_mm: 105 }] }); await save(i, { seams: [] }); r = await submit(i); check("拿掉騎縫：從主管重簽", !r.error && get(i).step === "dept_head", msg(r));
i = await back({}); await save(i, { seams: [{ seal_id: b1, y_mm: 105 }] }); r = await submit(i); check("加上騎縫：從主管重簽", !r.error && get(i).step === "dept_head", msg(r));
i = await back({}); sql(`update contracts set submitted_key=submitted_key - 'seams' where id=${i}`); await save(i, { title: "x" }); r = await submit(i); check("升級前送出的合約（沒有騎縫）不會被迫重簽", !r.error && get(i).step === "contract_admin", msg(r));
i = await back({ seams: [{ seal_id: b1, y_mm: 105 }] }); await save(i, { title: "舊網站" }); check("舊網站沒帶騎縫：維持原樣", get(i).seams.length === 1); r = await submit(i); check("舊網站重送回原關", !r.error && get(i).step === "contract_admin", msg(r));
r = await save(i, { seams: [] }); check("簽核中不能改騎縫", !!r.error && get(i).seams.length === 1);
check("不能直接改表", !!(await P.from("contracts").update({ seams: [] }).eq("id", i)).error && get(i).seams.length === 1);
r = await P.rpc("contract_key", { c: {} }); check("contract_key 前端呼叫不到", !!r.error); r = await P.rpc("contract_seam_guard", {}); check("contract_seam_guard 前端呼叫不到", !!r.error);
check("觸發器排在檔案檢查之後", sql("select string_agg(tgname, ',' order by tgname) from pg_trigger where tgrelid='contracts'::regclass and tgname like 'contract_%guard'") === "contract_file_guard,contract_party_guard,contract_seam_guard");
// 走到蓋章
r = await trySend({ seams: [{ seal_id: b1, y_mm: 105 }] }); await act(M, r.id, "核准", H); await act(A, r.id, "核准", { kind: "付款" }); await act(A, r.id, "核准", { period_ok: true, violation: "無" }); await act(A, r.id, "核准", { violation: "無" });
check("有騎縫的走得到待用印", get(r.id).status === "待用印"); sql(`select contract_assign_no(${r.id},'PN261201777')`); const z = await A.rpc("contract_stamp", { p_id: r.id, p_rev: get(r.id).rev, p_seal: b1 }); check("蓋得了章", !z.error, msg(z));
console.log(`\n通過 ${pass}，失敗 ${fail}`); process.exit(fail ? 1 : 0);
