-- 紙本用印：申請人自己上傳收回的合約歸檔（2026-12-07）
-- 一句話：紙本每顆章都蓋好後，系統寄信給申請人（附用印單，印出來當紙本封面）；申請人收回合約後
--         在合約頁上傳掃描檔，mini 加上用印單封面存進 NAS，合約直接變「已簽收」，不用再簽收。
-- - 紙本的「待廠商用印」也可以直接上傳（上傳＝對方已用印，會一併記「廠商已用印」）。
-- - 紙本的歸檔待辦改給申請人；電子用印仍由管理部歸檔。管理部仍可代為上傳紙本（備援）。
-- - 新增 contract_bot_slip：寄信的機器人產生用印單用（只有機器人帳號能叫）。
-- 接在 20261214000000 之後，可重複執行。
begin;

alter table public.contract_mails drop constraint if exists contract_mails_kind_check;
alter table public.contract_mails add constraint contract_mails_kind_check check (kind in ('pdf','link','link_own','done','done_own','reject_own','back_own','stamped_own'));

create or replace function public.contract_stamp(p_id bigint, p_rev integer, p_seal bigint) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; done boolean;
begin
  c := public.contract_lock(p_id, p_rev);
  if c.status <> '待用印' then raise exception '這份合約現在不能用印'; end if;
  if not coalesce(p_seal = any(c.seal_ids), false) then raise exception '這份合約沒有用到這顆章'; end if;
  if not public.has_duty('seal_keeper', null, p_seal) then raise exception '只有這顆章的保管人可以用印'; end if;
  if c.seal_mode <> '紙本' then raise exception '電子套印還沒開放'; end if;
  if c.contract_no is null then raise exception '還沒取得合約編號，不能用印'; end if;
  if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = p_seal) then
    raise exception '這顆章已經蓋過了'; end if;
  perform public.contract_log(c, 'seal_keeper', '用印', p_seal, public.contract_behalf('seal_keeper', null, p_seal));
  select not exists (select 1 from unnest(c.seal_ids) i where not exists (
    select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = i)) into done;
  update public.contracts set status = case when not done then '待用印' when c.vendor_signed then '待歸檔' else '待廠商用印' end,
    step = case when done then null else c.step end, rev = rev + 1, updated_at = now() where id = c.id;
  -- 全部蓋好：寄信請申請人領回合約、收回後上傳（附用印單當封面）
  if done then insert into public.contract_mails (contract_id, kind) values (c.id, 'stamped_own'); end if;
end $$;
revoke all on function public.contract_stamp(bigint, integer, bigint) from public, anon;
grant execute on function public.contract_stamp(bigint, integer, bigint) to authenticated;

create or replace function public.contract_finish(p_id bigint, p_rev integer, p_action text, p_text text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; me boolean; adm boolean; st text; bh bigint;
begin
  c := public.contract_lock(p_id, p_rev);
  me  := coalesce(c.applicant_id = public.app_user_id(), false);
  adm := public.has_duty('contract_admin');
  if adm then bh := public.contract_behalf('contract_admin', null, null); end if;
  if p_action = '廠商已用印' then
    if c.status <> '待廠商用印' or not (me or adm) then raise exception '現在不能做這個動作'; end if;
    st := '待歸檔'; if me then bh := null; end if;
  elsif p_action = '歸檔' then
    -- 紙本：申請人上傳收回的合約（待廠商用印也可以，上傳就代表對方已用印）；電子：管理部
    if not (c.status = '待歸檔' or (c.status = '待廠商用印' and c.seal_mode = '紙本')) then raise exception '這份合約現在不能歸檔'; end if;
    if not (adm or (me and c.seal_mode = '紙本')) then raise exception '只有申請人或管理部可以歸檔'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '請填歸檔位置'; end if;
    if me then bh := null; end if;
    if c.status = '待廠商用印' then
      perform public.contract_log(c, case when me then 'applicant' else 'contract_admin' end, '廠商已用印', null, bh, '{}', '上傳收回的合約');
    end if;
    st := case when me then '已簽收' else '已歸檔' end;   -- 申請人自己上傳就不用再簽收
  elsif p_action = '簽收' then
    if c.status <> '已歸檔' or not me then raise exception '只有申請人可以簽收'; end if;
    st := '已簽收'; bh := null;
  elsif p_action = '作廢' then
    if not (me and c.status in ('草稿','退回') or adm and c.status in ('簽核中','律師審閱中','退回','待用印')) then raise exception '現在不能作廢'; end if;
    if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.action = '用印') then raise exception '已經蓋過章，不能作廢'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '作廢要寫原因'; end if;
    st := '作廢'; if me then bh := null; end if;
  elsif p_action = '注銷' then
    -- 蓋過章但不要了（測試、簽錯、對方反悔）：不歸檔，登記表標已注銷，號碼保留不重用
    if not (me or adm) then raise exception '只有申請人或管理部可以注銷'; end if;
    if c.status not in ('待用印','待廠商用印','待歸檔') then raise exception '現在不能注銷'; end if;
    if c.status = '待用印' and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.action = '用印') then raise exception '還沒蓋章，請用作廢'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '注銷要寫原因'; end if;
    st := '已注銷'; if me then bh := null; end if;
  else raise exception '不認得的動作'; end if;
  update public.contracts set status = st, step = null, location = case when p_action = '歸檔' then btrim(p_text) else location end,
    rev = rev + 1, updated_at = now() where id = c.id;
  perform public.contract_log(c, case when me and (p_action <> '歸檔' or c.seal_mode = '紙本') then 'applicant' else 'contract_admin' end, p_action, null, bh, '{}', p_text);
end $$;
revoke all on function public.contract_finish(bigint, integer, text, text) from public, anon;
grant execute on function public.contract_finish(bigint, integer, text, text) to authenticated;

create or replace function public.contract_todo() returns table(contract_id bigint, task text, seal_id bigint)
language sql stable security definer set search_path = public as $$
  select c.id, 'sign', null::bigint from public.contracts c
   where c.status in ('簽核中','律師審閱中') and public.has_duty(c.step, c.dept_id)
  union all
  select c.id, 'stamp', s from public.contracts c, unnest(c.seal_ids) s
   where c.status = '待用印' and public.has_duty('seal_keeper', null, s)
     and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = s)
  union all
  -- 紙本：申請人上傳收回的合約；電子：管理部歸檔
  select c.id, 'archive', null from public.contracts c
   where (c.seal_mode = '紙本' and c.status in ('待廠商用印','待歸檔') and c.applicant_id = public.app_user_id())
      or (c.seal_mode <> '紙本' and c.status = '待歸檔' and public.has_duty('contract_admin'))
$$;
revoke all on function public.contract_todo() from public, anon;
grant execute on function public.contract_todo() to authenticated;

-- 寄「用印完成」信時產生用印單：欄位和網頁版讀到的一樣
create or replace function public.contract_bot_slip(p_id bigint) returns jsonb
language plpgsql stable security definer set search_path = public as $$
declare out jsonb;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  select jsonb_build_object(
      'c', to_jsonb(c) || jsonb_build_object('contract_steps', coalesce((select jsonb_agg(to_jsonb(s) order by s.id) from public.contract_steps s where s.contract_id = c.id), '[]'::jsonb)),
      'companies', (select coalesce(jsonb_agg(to_jsonb(k) order by k.sort), '[]'::jsonb) from public.companies k),
      'seals', (select coalesce(jsonb_agg(to_jsonb(x) order by x.id), '[]'::jsonb) from public.seals x),
      'depts', (select coalesce(jsonb_agg(to_jsonb(d) order by d.id), '[]'::jsonb) from public.departments d),
      'people', (select coalesce(jsonb_agg(jsonb_build_object('id', u.id, 'name', u.name)), '[]'::jsonb) from public.users u
                  where u.id = c.applicant_id or u.id in (select s.actor_id from public.contract_steps s where s.contract_id = c.id
                                                          union select s.behalf_id from public.contract_steps s where s.contract_id = c.id)))
    into out from public.contracts c where c.id = p_id and c.status <> '草稿';
  if out is null then raise exception '找不到這份合約'; end if;
  return out;
end $$;
revoke all on function public.contract_bot_slip(bigint) from public, anon;
grant execute on function public.contract_bot_slip(bigint) to authenticated;

commit;
