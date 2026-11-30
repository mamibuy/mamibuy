-- 合約用印 第 2B 期：合約檔登記、框位檢查、mini 的機器人帳號
-- 一句話：檔案本體在 mini，這裡只登記「誰上傳了哪個檔、每頁多大」；送出時檢查檔案與框位。可以重複執行。
-- 前置：20261201000000_contract_phase2a.sql
--
-- mini 用機器人帳號登入（Auth 帳號，不在 users 表，所以讀不到任何業務資料），只能呼叫 contract_bot_* 函式（取號的在 20261203000000），
-- 不需要把 service_role 金鑰放在 mini。機器人帳號由管理員在 SQL Editor 登記到 contract_bots。

begin;

create table if not exists public.contract_bots (
  auth_id uuid primary key references auth.users(id) on delete cascade,
  note    text
);
create table if not exists public.contract_files (
  id          bigint generated always as identity primary key,
  sha256      text not null check (sha256 ~ '^[0-9a-f]{64}$'),
  uploader_id bigint not null references public.users(id) on delete restrict,
  bytes       int not null check (bytes > 0),
  pages       jsonb not null check (jsonb_typeof(pages) = 'array' and jsonb_array_length(pages) between 1 and 200),  -- [{w,h}] 公釐
  at          timestamptz not null default now(),
  unique (sha256, uploader_id)
);
alter table public.contract_bots  enable row level security;
alter table public.contract_files enable row level security;
revoke all on table public.contract_bots, public.contract_files from public, anon, authenticated;

create or replace function public.contract_is_bot() returns boolean
language sql stable security definer set search_path = public as $$
  select auth.uid() is not null and exists (select 1 from public.contract_bots b where b.auth_id = auth.uid())
$$;
create or replace function public.contract_bot_file(p_sha text, p_uploader bigint, p_bytes int, p_pages jsonb) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  if not exists (select 1 from public.users u where u.id = p_uploader and u.active is true) then raise exception '帳號已停用或不存在'; end if;
  insert into public.contract_files (sha256, uploader_id, bytes, pages) values (p_sha, p_uploader, p_bytes, p_pages)
  on conflict (sha256, uploader_id) do nothing;
end $$;

-- 看檔：看得到這份合約，而且檔案真的是申請人自己上傳的，才回傳雜湊（擋「填別人檔案的雜湊來偷看」）
create or replace function public.contract_file_sha(p_id bigint) returns text
language sql stable security definer set search_path = public as $$
  select c.file_sha256 from public.contracts c
   where c.id = p_id and public.contract_visible(p_id)
     and exists (select 1 from public.contract_files f where f.sha256 = c.file_sha256 and f.uploader_id = c.applicant_id)
$$;

-- 送出／重送時檢查檔案與框位。框位 {page, seal_id, x_mm, y_mm, rotate}：x、y 是印章中心，頁面左上角為原點
create or replace function public.contract_file_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare pg jsonb; m jsonb; p jsonb;
begin
  if not (old.status in ('草稿','退回') and new.status in ('簽核中','待用印')) then return new; end if;
  select pages into pg from public.contract_files where sha256 = new.file_sha256 and uploader_id = new.applicant_id;
  if pg is null then raise exception '合約檔還沒上傳完成，請重新選檔'; end if;
  if jsonb_array_length(new.marks) > 500 then raise exception '用印位置太多'; end if;
  for m in select * from jsonb_array_elements(new.marks) loop
    if jsonb_typeof(m) is distinct from 'object' or jsonb_typeof(m->'page') is distinct from 'number' or jsonb_typeof(m->'seal_id') is distinct from 'number'
       or jsonb_typeof(m->'x_mm') is distinct from 'number' or jsonb_typeof(m->'y_mm') is distinct from 'number'
       or coalesce(m->>'rotate', '0') not in ('0','90','180','270') then raise exception '用印位置格式不對'; end if;
    if (m->>'page') !~ '^[0-9]{1,4}$' or (m->>'seal_id') !~ '^[0-9]{1,15}$' then raise exception '用印位置格式不對'; end if;
    p := pg -> ((m->>'page')::int - 1);
    if (m->>'page')::int < 1 or p is null then raise exception '用印位置的頁數超出合約檔'; end if;
    if not coalesce((m->>'x_mm')::numeric between 0 and (p->>'w')::numeric and (m->>'y_mm')::numeric between 0 and (p->>'h')::numeric, false) then
      raise exception '用印位置超出頁面'; end if;
    if not coalesce((m->>'seal_id')::bigint = any(new.seal_ids), false) then raise exception '用印位置用到沒有申請的印章'; end if;
  end loop;
  if exists (select 1 from unnest(new.seal_ids) s where not exists (
       select 1 from jsonb_array_elements(new.marks) x where (x->>'seal_id') = s::text)) then
    raise exception '每顆申請的印章都要框一個位置'; end if;
  return new;
end $$;
drop trigger if exists contract_file_guard on public.contracts;
create trigger contract_file_guard before update on public.contracts for each row execute function public.contract_file_guard();

do $$ declare f text; t text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_is_bot','contract_bot_file','contract_file_sha','contract_file_guard') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_bot_file','contract_file_sha') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  foreach t in array array['contract_bots','contract_files'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

commit;
