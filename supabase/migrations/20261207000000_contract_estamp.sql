-- 合約電子用印（2026-12-01）
-- 一句話：保管人重新輸入密碼按「用印」，每顆章都按過後 mini 自動套印，蓋好的檔登記指紋並鎖定。
-- 新增 2 張表、8 支函式，重寫 contract_submit 的一行。開關預設關閉：執行後跟現在完全一樣，不能選電子。
-- 接在 20261206000000 之後，可重複執行。
begin;

-- 開關（只有一列）。two_people＝申請人、核准過的人不能用印
create table if not exists public.contract_estamp_settings (
  id          int primary key default 1 check (id = 1),
  enabled     boolean not null default false,
  two_people  boolean not null default true,
  company_ids bigint[] not null default '{}',
  kinds       text[] not null default '{}' check (kinds <@ array['制式','非制式'])
);
insert into public.contract_estamp_settings (id) values (1) on conflict do nothing;
alter table public.contract_estamp_settings enable row level security;
revoke all on table public.contract_estamp_settings from public, anon, authenticated;
grant select, update (enabled, two_people, company_ids, kinds) on table public.contract_estamp_settings to authenticated;
drop policy if exists contract_estamp_settings_select on public.contract_estamp_settings;
create policy contract_estamp_settings_select on public.contract_estamp_settings for select to authenticated using (public.app_user_id() is not null);
drop policy if exists contract_estamp_settings_update on public.contract_estamp_settings;
create policy contract_estamp_settings_update on public.contract_estamp_settings for update to authenticated
  using (coalesce(public.app_role() = 'admin', false)) with check (coalesce(public.app_role() = 'admin', false));

-- 每份合約一列：每顆章都按過才建立；sha256 有值＝套印完成，之後不能改
create table if not exists public.contract_estamps (
  contract_id bigint primary key references public.contracts(id) on delete restrict,
  code        text not null unique check (code ~ '^[0-9a-f]{32}$'),
  source_sha  text not null,
  sha256      text check (sha256 ~ '^[0-9a-f]{64}$'),
  bytes       int check (bytes > 0),
  asked_at    timestamptz not null default now(),
  done_at     timestamptz,
  error       text,
  check ((sha256 is null) = (done_at is null) and (sha256 is null) = (bytes is null))
);
alter table public.contract_estamps enable row level security;
revoke all on table public.contract_estamps from public, anon, authenticated;
grant select on table public.contract_estamps to authenticated;
drop policy if exists contract_estamps_select on public.contract_estamps;
create policy contract_estamps_select on public.contract_estamps for select to authenticated using (public.contract_visible(contract_id));
create or replace function public.contract_estamps_lock() returns trigger language plpgsql set search_path = public as $$
begin
  if tg_op = 'DELETE' or old.sha256 is not null then raise exception '電子用印完成後不能更改'; end if;
  if (new.contract_id, new.code, new.source_sha, new.asked_at) is distinct from (old.contract_id, old.code, old.source_sha, old.asked_at) then raise exception '電子用印的登記不能更改'; end if;
  return new;
end $$;
drop trigger if exists contract_estamps_lock on public.contract_estamps;
create trigger contract_estamps_lock before update or delete on public.contract_estamps for each row execute function public.contract_estamps_lock();

create or replace function public.contract_estamp_allowed(c public.contracts) returns boolean
language sql stable security definer set search_path = public as $$
  select coalesce((select s.enabled and cardinality(c.company_ids) > 0 and c.company_ids <@ s.company_ids and c.kind = any(s.kinds) from public.contract_estamp_settings s), false)
$$;
-- 3 分鐘內真的輸入過密碼（看登入憑證裡的驗證時間；換發憑證不會更新這個時間）
create or replace function public.contract_fresh_password() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from jsonb_array_elements(case when jsonb_typeof(auth.jwt()->'amr') = 'array' then auth.jwt()->'amr' else '[]' end) a
    where a->>'method' = 'password' and (a->>'timestamp') ~ '^[0-9]{1,12}$'
      and (a->>'timestamp')::bigint between extract(epoch from now())::bigint - 180 and extract(epoch from now())::bigint + 60)
$$;
create or replace function public.contract_submit(p_id bigint, p_rev int) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; k jsonb; s text; again boolean; r text[];
begin
  c := public.contract_lock(p_id, p_rev);
  if c.applicant_id is distinct from public.app_user_id() or c.status not in ('草稿','退回') then raise exception '這份合約現在不能送出'; end if;
  if c.seal_mode = '電子' and not public.contract_estamp_allowed(c) then raise exception '這份合約現在不能用電子用印，請改選紙本'; end if;
  if not c.is_final then raise exception '請先確認是最終版本'; end if;
  if c.counterparty is null or c.starts_on is null or c.ends_on is null or c.summary is null then raise exception '對象、期間、摘要都要填'; end if;
  if cardinality(c.company_ids) = 0 or cardinality(c.seal_ids) = 0 then raise exception '請選公司與印章'; end if;
  if c.file_sha256 is null then raise exception '請先選合約檔'; end if;
  if not exists (select 1 from public.departments d where d.id = c.dept_id and d.active) then raise exception '這個部門已停用'; end if;
  if exists (select 1 from unnest(c.seal_ids) i where not exists (
       select 1 from public.seals x join public.companies k on k.id = x.company_id
        where x.id = i and x.active and k.seal_enabled)) then raise exception '選到的印章已停用'; end if;
  if exists (select 1 from unnest(c.company_ids) i where not exists (
       select 1 from public.seals x where x.company_id = i and x.id = any(c.seal_ids))) then raise exception '每家公司至少要選一顆章'; end if;
  if exists (select 1 from unnest(c.seal_ids) i where not public.contract_has_holder('seal_keeper', null, i)) then raise exception '有印章還沒指定保管人'; end if;

  k := public.contract_key(c);
  again := coalesce(c.status = '退回' and (c.step = any(c.route) or c.step = 'seal_keeper') and k = c.submitted_key, false);   -- 只改名稱、摘要 → 回退回的那一關
  if again then r := c.route;
  else r := case when c.kind = '制式' then array['dept_head','contract_admin']
                 else array['dept_head','contract_finance','contract_admin','chairman'] end;
  end if;
  foreach s in array r loop
    if not public.contract_has_holder(s, c.dept_id, null) then raise exception '有簽核關卡還沒指定簽核人，請找管理員設定'; end if;
  end loop;
  update public.contracts set status = case when again and c.step = 'seal_keeper' then '待用印' else '簽核中' end, route = r, step = case when again then c.step else r[1] end,
    round = case when again then c.round else c.round + 1 end, submitted_key = k, rev = rev + 1, updated_at = now()
   where id = c.id returning * into c;
  perform public.contract_log(c, 'applicant', case when c.round = 1 and not again then '送出' else '重送' end);
end $$;

-- 保管人按「用印」（一顆一次）。最後一顆按下時登記，交給 mini 套印
create or replace function public.contract_estamp(p_id bigint, p_rev int, p_seal bigint) returns boolean
language plpgsql security definer set search_path = public as $$
declare c public.contracts; me bigint := public.app_user_id(); bh bigint;
begin
  c := public.contract_lock(p_id, p_rev);
  if c.status <> '待用印' or c.seal_mode <> '電子' then raise exception '這份合約現在不能電子用印'; end if;
  if not public.contract_estamp_allowed(c) then raise exception '電子用印已關閉，請找管理員'; end if;
  if not coalesce(p_seal = any(c.seal_ids), false) then raise exception '這份合約沒有用到這顆章'; end if;
  if not public.has_duty('seal_keeper', null, p_seal) then raise exception '只有這顆章的保管人可以用印'; end if;
  if not public.contract_fresh_password() then raise exception '請重新輸入密碼'; end if;
  bh := public.contract_behalf('seal_keeper', null, p_seal);
  if (select two_people from public.contract_estamp_settings) and (c.applicant_id in (me, bh)
      or exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '核准' and (x.actor_id in (me, bh) or x.behalf_id in (me, bh)))) then
    raise exception '申請人或核准過這份合約的人不能用印，要由另一個人用印'; end if;
  if c.contract_no is null then raise exception '還沒取得合約編號，不能用印'; end if;
  if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = p_seal) then raise exception '這顆章已經按過了'; end if;
  perform public.contract_log(c, 'seal_keeper', '用印', p_seal, bh, '{"method":"電子"}');
  update public.contracts set rev = rev + 1, updated_at = now() where id = c.id;
  if exists (select 1 from unnest(c.seal_ids) i where not exists (
       select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = i)) then return false; end if;
  insert into public.contract_estamps (contract_id, code, source_sha) values (c.id, replace(gen_random_uuid()::text, '-', ''), c.file_sha256);
  return true;
end $$;
-- 蓋好的檔：看得到這份合約的人才拿得到指紋
create or replace function public.contract_estamp_sha(p_id bigint) returns text
language sql stable security definer set search_path = public as $$
  select e.sha256 from public.contract_estamps e where e.contract_id = p_id and public.contract_visible(p_id)
$$;
-- ── mini 用（只有機器人）──
create or replace function public.contract_bot_estamp_jobs() returns jsonb
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  return coalesce((select jsonb_agg(jsonb_build_object('code', e.code, 'asked_at', e.asked_at, 'c', to_jsonb(c),
      'steps', (select jsonb_agg(to_jsonb(s) order by s.id) from public.contract_steps s where s.contract_id = c.id),
      'seals', (select jsonb_agg(to_jsonb(s) order by s.id) from public.seals s), 'companies', (select jsonb_agg(to_jsonb(k) order by k.sort) from public.companies k),
      'depts', (select jsonb_agg(to_jsonb(d)) from public.departments d),
      'people', (select jsonb_agg(jsonb_build_object('id', u.id, 'name', u.name)) from public.users u where u.id = c.applicant_id
                  or exists (select 1 from public.contract_steps s where s.contract_id = c.id and u.id in (s.actor_id, s.behalf_id)))) order by e.asked_at)
    from public.contract_estamps e join public.contracts c on c.id = e.contract_id
   where e.sha256 is null and c.status = '待用印' and c.seal_mode = '電子' and c.file_sha256 = e.source_sha
     and (select enabled from public.contract_estamp_settings)), '[]');
end $$;
create or replace function public.contract_bot_estamped(p_id bigint, p_code text, p_source text, p_sha text, p_bytes int) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; e public.contract_estamps;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  select * into c from public.contracts where id = p_id for update;
  select * into e from public.contract_estamps where contract_id = p_id for update;
  if e.contract_id is null or e.sha256 is not null or e.code is distinct from p_code or e.source_sha is distinct from p_source or c.file_sha256 is distinct from p_source
     or c.status <> '待用印' or c.seal_mode <> '電子' or p_sha is not distinct from p_source or coalesce(p_sha, '') !~ '^[0-9a-f]{64}$' then raise exception '這份合約不能登記套印結果'; end if;
  if exists (select 1 from unnest(c.seal_ids) i where not exists (
       select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = i)) then raise exception '還有章沒有用印'; end if;
  update public.contract_estamps set sha256 = p_sha, bytes = p_bytes, done_at = now(), error = null where contract_id = p_id;
  update public.contracts set status = case when c.vendor_signed then '待歸檔' else '待廠商用印' end, step = null, rev = rev + 1, updated_at = now() where id = p_id;
end $$;
create or replace function public.contract_bot_estamp_error(p_id bigint, p_message text) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  update public.contract_estamps set error = left(coalesce(p_message, '不明錯誤'), 300) where contract_id = p_id and sha256 is null and error is distinct from left(coalesce(p_message, '不明錯誤'), 300);
end $$;
-- 查驗頁：只給編號、日期、公司、指紋
create or replace function public.contract_bot_verify(p_code text) returns jsonb
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  return (select jsonb_build_object('no', c.contract_no, 'at', e.done_at, 'sha256', e.sha256,
      'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)))
    from public.contract_estamps e join public.contracts c on c.id = e.contract_id where e.code = p_code and e.sha256 is not null);
end $$;

do $$ declare f text; t text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_estamps_lock','contract_estamp_allowed','contract_fresh_password','contract_submit','contract_estamp','contract_estamp_sha','contract_bot_estamp_jobs','contract_bot_estamped','contract_bot_estamp_error','contract_bot_verify') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_submit','contract_estamp','contract_estamp_sha','contract_bot_estamp_jobs','contract_bot_estamped','contract_bot_estamp_error','contract_bot_verify') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  foreach t in array array['contract_estamp_settings','contract_estamps'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

commit;
