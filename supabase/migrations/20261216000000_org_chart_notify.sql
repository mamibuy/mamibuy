-- 組織圖＋審核通知信（2026-12-07）
-- 一句話：帳號管理的每個人可以設部門、直屬主管、職稱（user_org），系統畫組織圖；
--         用印申請「部門主管」關卡改成申請人的直屬主管（沒設直屬主管才用合約設定的部門主管）；
--         每次輪到某人簽核或用印，系統寄「【用印審核】」通知信給他（自己剛做完、下一關還是自己就不寄）。
-- 接在 20261215000000 之後，可重複執行。
begin;

create table if not exists public.user_org (
  user_id    bigint primary key references public.users(id) on delete cascade,
  dept_id    bigint references public.departments(id) on delete set null,
  manager_id bigint references public.users(id) on delete set null,
  title      text check (title is null or length(title) <= 50),
  updated_at timestamptz not null default now(),
  check (manager_id is null or manager_id <> user_id)
);
alter table public.user_org enable row level security;
revoke all on table public.user_org from public, anon, authenticated;
drop policy if exists user_org_select on public.user_org;
create policy user_org_select on public.user_org for select to authenticated using (public.app_user_id() is not null);
grant select on table public.user_org to authenticated;

-- 只有管理員可以改；主管不能繞成一圈
create or replace function public.org_set(p_user bigint, p_dept bigint, p_manager bigint, p_title text default null) returns void
language plpgsql security definer set search_path = public as $$
declare cur bigint := p_manager; n int := 0;
begin
  if coalesce(public.app_role(), '') <> 'admin' then raise exception '只有管理員可以改組織圖'; end if;
  if not exists (select 1 from public.users where id = p_user) then raise exception '找不到這個人'; end if;
  if p_dept is not null and not exists (select 1 from public.departments where id = p_dept) then raise exception '找不到這個部門'; end if;
  if p_manager is not null and not exists (select 1 from public.users where id = p_manager) then raise exception '找不到這位主管'; end if;
  if p_manager = p_user then raise exception '直屬主管不能是自己'; end if;
  while cur is not null loop
    if cur = p_user then raise exception '主管關係繞成一圈了，請重新選'; end if;
    n := n + 1; if n > 50 then raise exception '主管層級太多'; end if;
    select o.manager_id into cur from public.user_org o where o.user_id = cur;
  end loop;
  insert into public.user_org (user_id, dept_id, manager_id, title, updated_at)
  values (p_user, p_dept, p_manager, nullif(btrim(p_title), ''), now())
  on conflict (user_id) do update set dept_id = excluded.dept_id, manager_id = excluded.manager_id, title = excluded.title, updated_at = now();
end $$;
revoke all on function public.org_set(bigint, bigint, bigint, text) from public, anon;
grant execute on function public.org_set(bigint, bigint, bigint, text) to authenticated;

-- 申請人的直屬主管（啟用中、不是自己）；沒有就回 null，改用合約設定的部門主管
create or replace function public.contract_head(c public.contracts) returns bigint
language sql stable security definer set search_path = public as $$
  select m.id from public.user_org o join public.users m on m.id = o.manager_id and m.active is true
   where o.user_id = c.applicant_id and o.manager_id <> c.applicant_id
$$;
revoke all on function public.contract_head(public.contracts) from public, anon;
grant execute on function public.contract_head(public.contracts) to authenticated;

create or replace function public.contract_can_sign(c public.contracts) returns boolean
language sql stable security definer set search_path = public as $$
  select case when c.step = 'dept_head' and public.contract_head(c) is not null
              then public.contract_head(c) = public.app_user_id()
              else public.has_duty(c.step, c.dept_id) end
$$;
revoke all on function public.contract_can_sign(public.contracts) from public, anon;
grant execute on function public.contract_can_sign(public.contracts) to authenticated;

CREATE OR REPLACE FUNCTION public.contract_act(p_id bigint, p_rev integer, p_action text, p_checks jsonb DEFAULT '{}'::jsonb, p_comment text DEFAULT NULL::text)
 RETURNS void
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare c public.contracts; k jsonb := coalesce(p_checks, '{}'); i int; nxt text; s text; bh bigint; sl bigint;
begin
  c := public.contract_lock(p_id, p_rev);
  -- 保管人在還沒蓋任何一顆章之前也可以退回
  if c.status = '待用印' and p_action = '退回' then
    select x into sl from unnest(c.seal_ids) x where public.has_duty('seal_keeper', null, x) limit 1;
    if sl is null then raise exception '只有印章保管人可以退回'; end if;
    if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印') then
      raise exception '已經蓋過章，不能退回'; end if;
    if coalesce(btrim(p_comment), '') = '' then raise exception '退回要寫原因'; end if;
    update public.contracts set status = '退回', is_final = false, rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, 'seal_keeper', '退回', null, public.contract_behalf('seal_keeper', null, sl), k, p_comment);
    return;
  end if;
  if c.status not in ('簽核中','律師審閱中') then raise exception '這份合約現在不在簽核中'; end if;
  if not public.contract_can_sign(c) then raise exception '現在不是輪到你簽'; end if;
  -- 部門主管關卡有直屬主管時就是本人簽，沒有代理
  bh := case when c.step = 'dept_head' and public.contract_head(c) is not null then null else public.contract_behalf(c.step, c.dept_id, null) end;

  if p_action = '退回' then
    if coalesce(btrim(p_comment), '') = '' then raise exception '退回要寫原因'; end if;
    update public.contracts set status = '退回', is_final = false, rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, c.step, '退回', null, bh, k, p_comment);
    return;
  elsif p_action = '送律師' then
    if c.step <> 'dept_head' or c.status <> '簽核中' then raise exception '只有部門主管關卡可以送律師'; end if;
    update public.contracts set status = '律師審閱中', rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, c.step, '送律師', null, bh, k, p_comment);
    return;
  elsif p_action is distinct from '核准' then raise exception '不認得的動作'; end if;

  if c.step = 'dept_head' then
    if k->>'mode_ok' is distinct from 'true' then raise exception '請確認用印方式'; end if;
    if c.status = '律師審閱中' and coalesce(k->>'lawyer_back', '') !~ '^\d{4}-\d{2}-\d{2}$' then raise exception '請填律師發還日期'; end if;
    if c.kind = '非制式' and coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
    if c.kind = '制式' then
      c.route := array['dept_head']
        || case when coalesce(k->>'send_finance','') = 'true' then array['contract_finance'] else '{}'::text[] end
        || array['contract_admin']
        || case when coalesce(k->>'send_chairman','') = 'true' then array['chairman'] else '{}'::text[] end;
    end if;
  elsif c.step = 'contract_finance' then
    if coalesce(k->>'kind', '') not in ('略','付款','收款') then raise exception '請選略／付款／收款'; end if;
  elsif c.step = 'contract_admin' then
    if k->>'period_ok' is distinct from 'true' then raise exception '請確認合約期間'; end if;
    if c.kind = '非制式' and coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
  elsif c.step = 'chairman' then
    if coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
  end if;

  i := array_position(c.route, c.step);
  if i is null then raise exception '簽核路線有問題，請找管理員'; end if;
  foreach s in array c.route[i+1:] loop
    if not public.contract_has_holder(s, c.dept_id, null) then raise exception '後面的關卡還沒指定簽核人，請找管理員設定'; end if;
  end loop;
  nxt := c.route[i+1];
  perform public.contract_log(c, c.step, '核准', null, bh, k, p_comment);
  update public.contracts set route = c.route, step = coalesce(nxt, 'seal_keeper'),
    status = case when nxt is null then '待用印' else '簽核中' end, rev = rev + 1, updated_at = now() where id = c.id;
end $function$;

CREATE OR REPLACE FUNCTION public.contract_visible(p_id bigint)
 RETURNS boolean
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select exists (
    select 1 from public.contracts c
     where c.id = p_id and public.app_user_id() is not null and (
       c.applicant_id = public.app_user_id()
       or (c.status <> '草稿' and (
            coalesce(public.app_role() = 'admin', false)
            or public.has_duty('contract_admin')
            or (c.status in ('簽核中','律師審閱中') and public.contract_can_sign(c))
            or (c.status in ('待用印','待廠商用印','待歸檔','已歸檔','已簽收')
                and exists (select 1 from unnest(c.seal_ids) s where public.has_duty('seal_keeper', null, s)))
            or exists (select 1 from public.contract_steps x
                        where x.contract_id = c.id and public.app_user_id() in (x.actor_id, x.behalf_id))))))
$function$;

create or replace function public.contract_todo() returns table(contract_id bigint, task text, seal_id bigint)
language sql stable security definer set search_path = public as $$
  select c.id, 'sign', null::bigint from public.contracts c
   where c.status in ('簽核中','律師審閱中') and public.contract_can_sign(c)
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

-- 現在輪到誰（含代理）：寄審核通知信用
create or replace function public.contract_holders(c public.contracts) returns table(user_id bigint, email text, note text)
language sql stable security definer set search_path = public as $$
  with h as (
    select public.contract_head(c) uid, null::bigint duty_id
     where c.status in ('簽核中','律師審閱中') and c.step = 'dept_head' and public.contract_head(c) is not null
    union all
    select d.user_id, d.id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where c.status in ('簽核中','律師審閱中') and d.duty = c.step and (d.dept_id is null or d.dept_id = c.dept_id)
       and not (c.step = 'dept_head' and public.contract_head(c) is not null)
    union all
    select d.user_id, d.id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where c.status = '待用印' and d.duty = 'seal_keeper' and d.seal_id = any(c.seal_ids)
       and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = d.seal_id)),
  p as (
    select uid from h
    union select g.delegate_id from h join public.duty_delegates g on g.duty_id = h.duty_id
     where (now() at time zone 'Asia/Taipei')::date between g.starts_on and g.ends_on)
  select u.id, u.email,
         case when c.status = '待用印' then '用印'
              else coalesce((select x.l from (values ('dept_head','部門主管'),('contract_finance','財會'),('contract_admin','管理部'),('chairman','董事長')) x(k, l) where x.k = c.step), '') || '簽核' end
    from p join public.users u on u.id = p.uid and u.active is true
$$;
revoke all on function public.contract_holders(public.contracts) from public, anon;

alter table public.contract_mails add column if not exists note text;
alter table public.contract_mails drop constraint if exists contract_mails_kind_check;
alter table public.contract_mails add constraint contract_mails_kind_check check (kind in ('pdf','link','link_own','done','done_own','reject_own','back_own','stamped_own','todo'));

-- 換關（送出、核准到下一關、全部核准進用印、退回後重送）就寄信給新的簽核人／保管人
create or replace function public.contract_notify() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if new.status in ('簽核中','待用印')
     and (old.status is distinct from new.status or old.step is distinct from new.step or old.round is distinct from new.round)
     and not (old.status = '律師審閱中' and new.status = '簽核中' and old.step = new.step) then
    insert into public.contract_mails (contract_id, kind, to_email, note)
    select distinct new.id, 'todo', h.email, h.note from public.contract_holders(new) h
     where h.user_id is distinct from public.app_user_id() and coalesce(h.email, '') <> '';
  end if;
  return null;
end $$;
revoke all on function public.contract_notify() from public, anon, authenticated;
drop trigger if exists contract_notify on public.contracts;
create trigger contract_notify after update of status, step, round on public.contracts for each row execute function public.contract_notify();

CREATE OR REPLACE FUNCTION public.contract_bot_mails()
 RETURNS jsonb
 LANGUAGE plpgsql
 SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
declare out jsonb;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  update public.contract_mails m set skipped = true where m.sent_at is null and not m.skipped and m.kind in ('link','link_own')
     and not exists (select 1 from public.contract_parties r where r.contract_id = m.contract_id and r.nonce = m.nonce and r.status = '等待' and r.expires_at > now());
  with t as (
    update public.contract_mails m set tries = m.tries + 1, tried_at = now() where m.id in (
      select x.id from public.contract_mails x where x.sent_at is null and not x.skipped and x.tries < 8
         and (x.tried_at is null or x.tried_at < now() - make_interval(mins => 5 * x.tries * x.tries)) order by x.id limit 10 for update skip locked)
    returning m.*)
  select coalesce(jsonb_agg(jsonb_build_object('id', t.id, 'kind', t.kind, 'nonce', t.nonce, 'to', coalesce(t.to_email, case when u.active then u.email end), 'contract_id', c.id, 'no', c.contract_no, 'archive', c.archive_no, 'who', c.counterparty, 'vendor', c.vendor_signed, 'title', c.title,
      'counterparty', coalesce(c.party->>'name', c.counterparty), 'type', c.party->>'type', 'applicant', u.name, 'applicant_email', case when u.active then u.email end,
      'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)),
      'sha256', coalesce(r.sha256, e.sha256), 'party_email', r.email, 'reason', r.reason, 'expires_at', r.expires_at, 'note', t.note, 'dept', (select dp.name from public.departments dp where dp.id = c.dept_id), 'summary', c.summary) order by t.id), '[]') into out
    from t join public.contracts c on c.id = t.contract_id join public.users u on u.id = c.applicant_id
    left join public.contract_estamps e on e.contract_id = c.id left join public.contract_parties r on r.contract_id = c.id;
  return out;
end $function$;

commit;
