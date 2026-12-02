-- 公文函歸檔＋合約查詢
-- 一句話：行政在系統領公文函號（DOC＋日期＋3 碼），上傳後由 mini 存進 NAS「公文函&其他」並填登記表「公文函」分頁；
--         合約登記表各合約分頁由 mini 定時匯入 contract_index，給管理部在系統裡查。可以重複執行。
-- 前置：20261208000000_contract_party.sql
-- 誰能用：管理部（contract_admin 職務，含代理）與管理員

begin;

-- 管理部或管理員
create or replace function public.doc_staff() returns boolean
language sql stable security definer set search_path = public as $$
  select public.app_user_id() is not null and (coalesce(public.app_role() = 'admin', false) or public.has_duty('contract_admin'))
$$;

-- ── 公文函 ──
create table if not exists public.official_docs (
  id           bigint generated always as identity primary key,
  doc_no       text not null unique check (doc_no ~ '^DOC[0-9]{9}$'),
  archive_no   text not null unique check (archive_no ~ '^[0-9]{3,6}$'),
  subject      text not null check (length(btrim(subject)) between 1 and 200),
  issuer       text not null check (length(btrim(issuer)) between 1 and 100),
  issued_on    date,
  note         text check (length(note) <= 500),
  applicant_id bigint not null references public.users(id) on delete restrict,
  status       text not null default '已領號' check (status in ('已領號','已歸檔','作廢')),
  location     text,
  file_sha256  text check (file_sha256 ~ '^[0-9a-f]{64}$'),
  created_at   timestamptz not null default now(),
  archived_at  timestamptz,
  rev          int not null default 1,
  sheet_data   jsonb,                -- 上次寫進登記表的內容；和現在不同就要再同步
  sheet_error  text
);
alter table public.official_docs enable row level security;
revoke all on table public.official_docs from public, anon, authenticated;
grant select on table public.official_docs to authenticated;
drop policy if exists official_docs_select on public.official_docs;
create policy official_docs_select on public.official_docs for select to authenticated using (public.doc_staff());

-- 登記表要的內容
create or replace function public.doc_sheet_data(d public.official_docs) returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object('archive', d.archive_no, 'no', d.doc_no, 'subject', d.subject, 'issuer', d.issuer,
    'issued_on', coalesce(to_char(d.issued_on, 'YYYY/MM/DD'), ''),
    'date', to_char(d.created_at at time zone 'Asia/Taipei', 'YYYY/MM/DD'),
    'applicant', coalesce((select u.name from public.users u where u.id = d.applicant_id), ''),
    'status', d.status, 'location', coalesce(d.location, ''), 'note', coalesce(d.note, ''))
$$;

-- 領號：號碼由資料庫給（「公文函」分頁只有系統在寫，不會和人工撞號）
create or replace function public.doc_take(p_subject text, p_issuer text, p_issued_on date default null, p_note text default null) returns public.official_docs
language plpgsql security definer set search_path = public as $$
declare d public.official_docs; pre text; n int; a int;
begin
  if not public.doc_staff() then raise exception '只有管理部可以領公文函號'; end if;
  if coalesce(btrim(p_subject), '') = '' then raise exception '請填主旨'; end if;
  if coalesce(btrim(p_issuer), '') = '' then raise exception '請填發文機關'; end if;
  perform pg_advisory_xact_lock(20261209);
  pre := 'DOC' || to_char(now() at time zone 'Asia/Taipei', 'YYMMDD');
  select coalesce(max(substr(doc_no, 10)::int), 0) + 1 into n from public.official_docs where doc_no like pre || '%';
  if n > 999 then raise exception '今天的公文函號已用完'; end if;
  select coalesce(max(archive_no::int), 0) + 1 into a from public.official_docs;
  insert into public.official_docs (doc_no, archive_no, subject, issuer, issued_on, note, applicant_id)
  values (pre || lpad(n::text, 3, '0'), lpad(a::text, 3, '0'), btrim(p_subject), btrim(p_issuer), p_issued_on, nullif(btrim(p_note), ''), public.app_user_id())
  returning * into d;
  return d;
end $$;

-- 歸檔：mini 把檔存進 NAS 後，用行政自己的登入呼叫
create or replace function public.doc_archive(p_id bigint, p_rev int, p_location text, p_sha text) returns void
language plpgsql security definer set search_path = public as $$
declare d public.official_docs;
begin
  if not public.doc_staff() then raise exception '只有管理部可以歸檔'; end if;
  select * into d from public.official_docs where id = p_id for update;
  if d.id is null then raise exception '找不到這份公文函'; end if;
  if d.rev is distinct from p_rev then raise exception '這份公文函剛剛有更新，請重新整理再操作'; end if;
  if d.status <> '已領號' then raise exception '這份公文函現在不能歸檔'; end if;
  if coalesce(btrim(p_location), '') = '' or coalesce(p_sha, '') !~ '^[0-9a-f]{64}$' then raise exception '歸檔資料不完整'; end if;
  update public.official_docs set status = '已歸檔', location = btrim(p_location), file_sha256 = p_sha, archived_at = now(), rev = rev + 1 where id = p_id;
end $$;

create or replace function public.doc_void(p_id bigint, p_rev int, p_reason text) returns void
language plpgsql security definer set search_path = public as $$
declare d public.official_docs;
begin
  if not public.doc_staff() then raise exception '只有管理部可以作廢'; end if;
  select * into d from public.official_docs where id = p_id for update;
  if d.id is null then raise exception '找不到這份公文函'; end if;
  if d.rev is distinct from p_rev then raise exception '這份公文函剛剛有更新，請重新整理再操作'; end if;
  if d.status <> '已領號' then raise exception '已歸檔的公文函不能作廢'; end if;
  if coalesce(btrim(p_reason), '') = '' then raise exception '作廢要寫原因'; end if;
  update public.official_docs set status = '作廢', note = left(concat_ws('／', note, '作廢：' || btrim(p_reason)), 500), rev = rev + 1 where id = p_id;
end $$;

-- mini：要寫進登記表的公文函
create or replace function public.contract_bot_doc_jobs() returns jsonb
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  return coalesce((select jsonb_agg(jsonb_build_object('id', d.id, 'data', public.doc_sheet_data(d), 'old', coalesce(d.sheet_data, '{}')) order by d.id)
    from public.official_docs d where d.sheet_data is distinct from public.doc_sheet_data(d)), '[]');
end $$;
create or replace function public.contract_bot_doc_synced(p_id bigint, p_data jsonb, p_error text default null) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  if p_error is not null then update public.official_docs set sheet_error = left(p_error, 500) where id = p_id; return; end if;
  update public.official_docs set sheet_data = p_data, sheet_error = null where id = p_id;
end $$;

-- ── 合約查詢：登記表合約分頁的副本（只讀；由 mini 整個分頁覆蓋）──
create table if not exists public.contract_index (
  tab          text not null,
  row_no       int not null,
  archive      text,
  no           text,
  title        text,
  counterparty text,
  taken_on     text,
  applicant    text,
  status       text,
  location     text,
  cells        jsonb not null default '{}',   -- 這一列所有有字的格 {標題: 值}
  synced_at    timestamptz not null default now(),
  primary key (tab, row_no)
);
create index if not exists contract_index_no_idx on public.contract_index(no);
alter table public.contract_index enable row level security;
revoke all on table public.contract_index from public, anon, authenticated;
grant select on table public.contract_index to authenticated;
drop policy if exists contract_index_select on public.contract_index;
create policy contract_index_select on public.contract_index for select to authenticated using (public.doc_staff());

-- 一個分頁分批送：第一批（p_first）先清掉舊的
drop function if exists public.contract_bot_index(text, jsonb);
create or replace function public.contract_bot_index(p_tab text, p_rows jsonb, p_first boolean default true) returns int
language plpgsql security definer set search_path = public as $$
declare n int;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  if coalesce(length(p_tab), 0) not between 1 and 100 or jsonb_typeof(p_rows) is distinct from 'array' or jsonb_array_length(p_rows) > 1000 then raise exception '內容格式不對'; end if;
  if p_first then delete from public.contract_index where tab = p_tab; end if;
  insert into public.contract_index (tab, row_no, archive, no, title, counterparty, taken_on, applicant, status, location, cells)
  select p_tab, (r->>'row')::int, left(r->>'archive', 50), left(r->>'no', 100), left(r->>'title', 500), left(r->>'counterparty', 300),
         left(r->>'taken_on', 50), left(r->>'applicant', 100), left(r->>'status', 100), left(r->>'location', 500), coalesce(r->'cells', '{}')
    from jsonb_array_elements(p_rows) r;
  get diagnostics n = row_count;
  return n;
end $$;
-- 登記表已經沒有的分頁
create or replace function public.contract_bot_index_keep(p_tabs text[]) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  delete from public.contract_index where not (tab = any(p_tabs));
end $$;

do $$ declare f text; t text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('doc_staff','doc_sheet_data','doc_take','doc_archive','doc_void','contract_bot_doc_jobs','contract_bot_doc_synced','contract_bot_index','contract_bot_index_keep') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('doc_staff','doc_take','doc_archive','doc_void','contract_bot_doc_jobs','contract_bot_doc_synced','contract_bot_index','contract_bot_index_keep') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  -- 合約查詢是整批覆蓋的副本，不記稽核（量大）；公文函要記
  foreach t in array array['official_docs'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

commit;
