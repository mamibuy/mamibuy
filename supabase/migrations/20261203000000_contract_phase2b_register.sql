-- 合約用印 第 2B 期：登記表取號與回填
-- 一句話：號碼由資料庫產生並先保留，mini 寫進登記表、讀回確認後才正式給號；之後內容有變再回填同一列。可以重複執行。
-- 前置：20261202000000_contract_phase2b.sql
--
-- 合約編號由 contract_bot_reserve 取「登記表最大號」和「資料庫最大號」較大者加一；
-- 歸檔流水號用登記表上預先編好的，機器人照順序送候選，資料庫取第一個還沒被用掉的。
-- 作廢的合約保留號碼，不會再給別人。

begin;

create table if not exists public.contract_register (
  contract_id bigint primary key references public.contracts(id) on delete restrict,
  contract_no text not null unique,
  archive_no  text not null,
  archive_n   bigint not null,
  dept_id     bigint not null references public.departments(id) on delete restrict,
  done        boolean not null default false,      -- 登記表已寫入並確認
  data        jsonb not null default '{}',         -- 上一次寫進登記表的內容
  unique (dept_id, archive_n)
);
create table if not exists public.contract_register_errors (
  contract_id bigint primary key references public.contracts(id) on delete restrict,
  message     text not null,
  at          timestamptz not null default now()
);
alter table public.contract_register        enable row level security;
alter table public.contract_register_errors enable row level security;
revoke all on table public.contract_register, public.contract_register_errors from public, anon, authenticated;
grant select on table public.contract_register_errors to authenticated;
drop policy if exists contract_register_errors_select on public.contract_register_errors;
create policy contract_register_errors_select on public.contract_register_errors for select to authenticated using (public.contract_visible(contract_id));

-- 申請日（台北）：第一次送出那天
create or replace function public.contract_submit_date(p_id bigint) returns date
language sql stable security definer set search_path = public as $$
  select (min(s.at) at time zone 'Asia/Taipei')::date from public.contract_steps s where s.contract_id = p_id and s.action = '送出'
$$;
-- 要寫進登記表的內容（全部是文字）；號碼由 contract_bot_jobs／reserve 另外加上
create or replace function public.contract_register_data(c public.contracts) returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object(
    'date', coalesce(to_char(public.contract_submit_date(c.id), 'YYYY/MM/DD'), ''),
    'applicant', (select u.name from public.users u where u.id = c.applicant_id),
    'company', coalesce((select string_agg(k.short_name, '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)), ''),
    'title', c.title, 'counterparty', coalesce(c.counterparty, ''), 'kind', c.kind,
    'starts_on', coalesce(to_char(c.starts_on, 'YYYY/MM/DD'), ''), 'ends_on', coalesce(to_char(c.ends_on, 'YYYY/MM/DD'), ''),
    'period', coalesce(to_char(c.starts_on, 'YYYY/MM/DD') || '～' || to_char(c.ends_on, 'YYYY/MM/DD'), ''),
    'summary', coalesce(c.summary, ''), 'copies', c.copies::text,
    'big_seal',   case when exists (select 1 from public.seals x where x.id = any(c.seal_ids) and x.kind = '大章') then 'V' else '' end,
    'small_seal', case when exists (select 1 from public.seals x where x.id = any(c.seal_ids) and x.kind = '小章') then 'V' else '' end,
    'status', c.status,
    'stamped_on', case when c.status in ('待廠商用印','待歸檔','已歸檔','已簽收') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'sent_on', case when c.status in ('待用印','待廠商用印','待歸檔','已歸檔','已簽收') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '核准') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'returned_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '廠商已用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'archived_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '歸檔') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'location', coalesce(c.location, ''))
$$;
-- 待辦：還沒有號的，或內容和登記表上一次寫的不同的。old＝上一次寫的
create or replace function public.contract_bot_jobs() returns jsonb
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  return coalesce((select jsonb_agg(j order by id) from (
    select c.id, jsonb_build_object('id', c.id, 'dept', d.code, 'tab', d.sheet_tab, 'prefix', d.code || to_char(public.contract_submit_date(c.id), 'YYMMDD'),
        'no', r.contract_no, 'archive', r.archive_no, 'done', coalesce(r.done, false), 'old', coalesce(r.data, '{}'), 'data', public.contract_register_data(c)) j
      from public.contracts c join public.departments d on d.id = c.dept_id
      left join public.contract_register r on r.contract_id = c.id
     where c.status <> '草稿' and public.contract_submit_date(c.id) is not null
       and (r.contract_id is not null or (c.contract_no is null and c.status <> '作廢'))
       and (not coalesce(r.done, false) or r.data is distinct from public.contract_register_data(c))
     order by c.id limit 100) q), '[]');
end $$;
-- 保留號碼。p_again＝登記表上剛好被人工用掉，換下一號（只有還沒正式給號時可以）
create or replace function public.contract_bot_reserve(p_id bigint, p_seen_seq int, p_archives text[], p_data jsonb, p_again text default null)
returns jsonb language plpgsql security definer set search_path = public as $$
declare c public.contracts; r public.contract_register; pre text; n int; a text;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  perform pg_advisory_xact_lock(20261203);
  select * into c from public.contracts where id = p_id for update;
  if c.id is null or c.status = '草稿' or c.contract_no is not null or public.contract_submit_date(p_id) is null then raise exception '這份合約不能取號'; end if;
  select * into r from public.contract_register where contract_id = p_id;
  if r.contract_id is not null and (r.done or p_again is distinct from r.contract_no) then
    return jsonb_build_object('no', r.contract_no, 'archive', r.archive_no, 'data', r.data);
  end if;
  if coalesce(p_seen_seq, -1) not between 0 and 999 or coalesce(cardinality(p_archives), 0) not between 1 and 50
     or exists (select 1 from unnest(p_archives) x where coalesce(x, '') !~ '^[0-9]{1,8}$') or jsonb_typeof(p_data) is distinct from 'object' then raise exception '登記表上的號碼不合理'; end if;
  select d.code || to_char(public.contract_submit_date(p_id), 'YYMMDD') into pre from public.departments d where d.id = c.dept_id;
  select greatest(p_seen_seq, coalesce(max(right(x, 3)::int), 0)) + 1 into n from (
    select contract_no x from public.contracts union all select contract_no from public.contract_register) q where x ~ ('^' || pre || '[0-9]{3}$');
  if n > 999 then raise exception '當天的號碼用完了'; end if;
  select x into a from unnest(p_archives) with ordinality u(x, i)
   where not exists (select 1 from public.contract_register t where t.dept_id = c.dept_id and t.archive_n = u.x::bigint and t.contract_id <> p_id) order by u.i limit 1;
  if a is null then raise exception '登記表上的歸檔流水號都被用掉了'; end if;
  insert into public.contract_register as t (contract_id, contract_no, archive_no, archive_n, dept_id, data)
  values (p_id, pre || lpad(n::text, 3, '0'), a, a::bigint, c.dept_id, p_data)
  on conflict (contract_id) do update set contract_no = excluded.contract_no, archive_no = excluded.archive_no, archive_n = excluded.archive_n, data = excluded.data
  returning * into r;
  return jsonb_build_object('no', r.contract_no, 'archive', r.archive_no, 'data', r.data);
end $$;
-- 登記表寫好並讀回確認後呼叫；第一次會正式給號
create or replace function public.contract_bot_synced(p_id bigint, p_no text, p_data jsonb) returns void
language plpgsql security definer set search_path = public as $$
declare r public.contract_register;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  if jsonb_typeof(p_data) is distinct from 'object' then raise exception '內容格式不對'; end if;
  select * into r from public.contract_register where contract_id = p_id for update;
  if r.contract_no is distinct from p_no or p_no is null then raise exception '號碼和保留的不一致'; end if;
  perform public.contract_assign_no(p_id, r.contract_no, r.archive_no);
  update public.contract_register set done = true, data = p_data where contract_id = p_id;
  delete from public.contract_register_errors where contract_id = p_id;
end $$;
create or replace function public.contract_bot_error(p_id bigint, p_message text) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  insert into public.contract_register_errors as e (contract_id, message) values (p_id, left(coalesce(p_message, '不明錯誤'), 300))
  on conflict (contract_id) do update set message = excluded.message, at = now() where e.message is distinct from excluded.message;
end $$;

do $$ declare f text; t text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_submit_date','contract_register_data','contract_bot_jobs','contract_bot_reserve','contract_bot_synced','contract_bot_error') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_bot_jobs','contract_bot_reserve','contract_bot_synced','contract_bot_error') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  foreach t in array array['contract_register'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

commit;
