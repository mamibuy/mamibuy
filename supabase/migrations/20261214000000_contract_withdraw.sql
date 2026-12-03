-- 合約撤回＋BD 部門改名（2026-12-03）
-- 一句話：申請人送出後、還沒蓋任何章之前，可以自己按「撤回」，合約回到「退回」狀態讓申請人修改再送；
--         只改名稱、摘要再送會回到撤回時那一關，改其他內容從部門主管重新簽（沿用 contract_submit 的退回規則）。
-- BD 部門名稱「和和研」改成「新事業部」（登記表分頁 sheet_tab 不動）。接在 20261213000000 之後，可重複執行。
begin;

alter table public.contract_steps drop constraint if exists contract_steps_action_check;
alter table public.contract_steps add constraint contract_steps_action_check check (action in
  ('送出','重送','核准','退回','送律師','用印','廠商已用印','歸檔','簽收','作廢','注銷','撤回'));

create or replace function public.contract_withdraw(p_id bigint, p_rev int, p_text text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts;
begin
  c := public.contract_lock(p_id, p_rev);
  if c.applicant_id is distinct from public.app_user_id() then raise exception '只有申請人可以撤回'; end if;
  if c.status not in ('簽核中','律師審閱中','待用印') then raise exception '現在不能撤回'; end if;
  if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印') then
    raise exception '已經蓋過章，不能撤回'; end if;
  update public.contracts set status = '退回', is_final = false, rev = rev + 1, updated_at = now() where id = c.id;
  perform public.contract_log(c, 'applicant', '撤回', null, null, '{}', coalesce(nullif(btrim(p_text), ''), '申請人撤回修改'));
end $$;
revoke all on function public.contract_withdraw(bigint, int, text) from public, anon;
grant execute on function public.contract_withdraw(bigint, int, text) to authenticated;

update public.departments set name = '新事業部' where code = 'BD' and name = '和和研';

commit;
