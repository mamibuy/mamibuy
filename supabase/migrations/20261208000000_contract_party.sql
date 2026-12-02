-- 合約電子用印：對方也用印（甲）／對方只收用印 PDF（乙）（2026-12-02）
-- 一句話：申請電子用印時先選甲或乙；用印完成後，乙＝寄 PDF 給申請人，甲＝給對方專用連結（法人上傳印章、自然人手寫簽名）。
-- contracts 加一欄 party（預設空的，原有資料不變）；新增 2 張表、12 支函式、2 個觸發器；重寫 contract_key／contract_save／contract_bot_estamped／contract_bot_verify。
-- 接在 20261207000000 之後，可重複執行。紙本合約完全不受影響。
-- party 格式：{"mode":"甲|乙","type":"法人|自然人","name":對方名稱,"email":可空白,"marks":[{"page","kind":"大章|小章|簽名","x_mm","y_mm","rotate"}]}
begin;

alter table public.contracts add column if not exists party jsonb;
do $$ begin
  if not exists (select 1 from pg_constraint where conname = 'contracts_party_object' and conrelid = 'public.contracts'::regclass) then
    alter table public.contracts add constraint contracts_party_object check (party is null or jsonb_typeof(party) = 'object');
  end if;
end $$;

-- 對方用印：每份合約一列。nonce 換掉＝舊連結失效；連結本身由 mini 用自己的金鑰算，資料庫裡沒有
create table if not exists public.contract_parties (
  contract_id bigint primary key references public.contracts(id) on delete restrict,
  nonce       uuid not null default gen_random_uuid(),
  status      text not null default '等待' check (status in ('等待','已簽','拒簽','已取消')),
  email       text,
  source_sha  text not null,
  expires_at  timestamptz not null default now() + interval '14 days',
  created_at  timestamptz not null default now(),
  viewed_at   timestamptz,
  signed_at   timestamptz,
  signer      jsonb,
  reason      text,
  sha256      text check (sha256 ~ '^[0-9a-f]{64}$'),
  bytes       int check (bytes > 0),
  check ((status = '已簽') = (sha256 is not null) and (sha256 is null) = (signed_at is null) and (sha256 is null) = (bytes is null))
);
create table if not exists public.contract_mails (
  id          bigint generated always as identity primary key,
  contract_id bigint not null references public.contracts(id) on delete restrict,
  kind        text not null check (kind in ('pdf','link','link_own','done','done_own','reject_own')),
  to_email    text,                                   -- 空白＝寄給申請人
  nonce       uuid,
  created_at  timestamptz not null default now(),
  tries       int not null default 0,
  tried_at    timestamptz,
  sent_at     timestamptz,
  error       text,
  skipped     boolean not null default false
);
create index if not exists contract_mails_todo on public.contract_mails(id) where sent_at is null and not skipped;
do $$ declare t text; begin
  foreach t in array array['contract_parties','contract_mails'] loop
    execute format('alter table public.%I enable row level security', t);
    execute format('revoke all on table public.%I from public, anon, authenticated', t);
    execute format('drop policy if exists %I on public.%I', t||'_select', t);
    execute format('create policy %I on public.%I for select to authenticated using (public.contract_visible(contract_id))', t||'_select', t);
  end loop;
end $$;
grant select (contract_id, status, email, expires_at, created_at, viewed_at, signed_at, signer, reason, sha256) on table public.contract_parties to authenticated;
grant select (id, contract_id, kind, to_email, created_at, sent_at, error, skipped) on table public.contract_mails to authenticated;

create or replace function public.contract_parties_lock() returns trigger language plpgsql set search_path = public as $$
begin
  if tg_op = 'DELETE' or old.status = '已簽' then raise exception '對方用印完成後不能更改'; end if;
  if (new.contract_id, new.source_sha, new.created_at) is distinct from (old.contract_id, old.source_sha, old.created_at) then raise exception '對方用印的登記不能更改'; end if;
  return new;
end $$;
drop trigger if exists contract_parties_lock on public.contract_parties;
create trigger contract_parties_lock before update or delete on public.contract_parties for each row execute function public.contract_parties_lock();

create or replace function public.contract_email_ok(p text) returns boolean language sql immutable set search_path = public as $$
  select coalesce(length(p) <= 254 and p ~ '^[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+([.][A-Za-z0-9-]+)+$', false)
$$;
create or replace function public.contract_key(c public.contracts) returns jsonb
language sql stable set search_path = public as $$
  select jsonb_build_object('company', c.company_ids, 'seal', c.seal_ids, 'kind', c.kind, 'mode', c.seal_mode,
    'vendor', c.vendor_signed, 'who', c.counterparty, 'from', c.starts_on, 'to', c.ends_on, 'copies', c.copies,
    'file', c.file_sha256, 'marks', c.marks)
    || case when c.seams = '[]'::jsonb then '{}'::jsonb else jsonb_build_object('seams', c.seams) end   -- 沒有騎縫的跟以前一樣，已退回的合約不會被迫重簽
    || case when c.party is null then '{}'::jsonb else jsonb_build_object('party', c.party - 'email') end   -- 只改對方 Email 不用重簽
$$;

create or replace function public.contract_save(p_id bigint, p_rev int, p jsonb) returns bigint
language plpgsql security definer set search_path = public as $$
declare c public.contracts; d bigint := nullif(p->>'dept_id','')::bigint; uid bigint := public.app_user_id(); v_dept bigint; v_co bigint[]; v_seal bigint[];
begin
  if uid is null then raise exception '帳號已停用或不存在'; end if;
  select coalesce(array_agg(distinct x::bigint order by x::bigint), '{}') into v_co   from jsonb_array_elements_text(coalesce(p->'company_ids','[]')) x;
  select coalesce(array_agg(distinct x::bigint order by x::bigint), '{}') into v_seal from jsonb_array_elements_text(coalesce(p->'seal_ids','[]')) x;
  if exists (select 1 from unnest(v_co) i where not exists (select 1 from public.companies k where k.id = i and k.seal_enabled)) then
    raise exception '選到沒有開放用印的公司'; end if;
  if exists (select 1 from unnest(v_seal) i where not exists (select 1 from public.seals s where s.id = i and s.active and s.company_id = any(v_co))) then
    raise exception '選到的印章不屬於這家公司，或已停用'; end if;

  if p_id is null then
    -- 有選就用選的；沒選才用管理員設的預設部門
    v_dept := coalesce(d, (select x.dept_id from public.user_departments x where x.user_id = uid));
    if v_dept is null then raise exception '請選部門'; end if;
    if not exists (select 1 from public.departments x where x.id = v_dept and x.active) then raise exception '選到的部門不存在或已停用'; end if;
    insert into public.contracts (applicant_id, dept_id, title) values (uid, v_dept, p->>'title') returning * into c;
  else
    c := public.contract_lock(p_id, p_rev);
    if c.applicant_id is distinct from uid or c.status not in ('草稿','退回') then raise exception '只有申請人能改草稿或退回的合約'; end if;
    v_dept := coalesce(d, c.dept_id);
    -- 編號開頭和簽核主管都跟著部門，送出過就不能換
    if v_dept <> c.dept_id and (c.status <> '草稿' or c.round > 0) then raise exception '送出過的合約不能換部門，請作廢後重新申請'; end if;
    -- 沒換部門的舊草稿就算部門停用也能存，送出時才擋
    if v_dept <> c.dept_id and not exists (select 1 from public.departments x where x.id = v_dept and x.active) then raise exception '選到的部門不存在或已停用'; end if;
  end if;
  update public.contracts set
    dept_id = v_dept, title = p->>'title', counterparty = nullif(btrim(p->>'counterparty'),''), summary = nullif(btrim(p->>'summary'),''),
    starts_on = nullif(p->>'starts_on','')::date, ends_on = nullif(p->>'ends_on','')::date,
    company_ids = v_co, seal_ids = v_seal, kind = coalesce(p->>'kind','非制式'), seal_mode = coalesce(p->>'seal_mode','紙本'),
    vendor_signed = coalesce((p->>'vendor_signed')::boolean, false), copies = coalesce(nullif(p->>'copies','')::int, 1),
    is_final = coalesce((p->>'is_final')::boolean, false), file_name = nullif(p->>'file_name',''),
    file_sha256 = nullif(p->>'file_sha256',''), marks = coalesce(p->'marks','[]'), seams = coalesce(p->'seams', c.seams),
    party = case when coalesce(p->>'seal_mode','紙本') <> '電子' or p->'party' = 'null'::jsonb then null when p ? 'party' then p->'party' else c.party end,
    rev = rev + 1, updated_at = now()
  where id = c.id;
  return c.id;
end $$;


-- 送出／重送時檢查甲乙與對方用印位置
create or replace function public.contract_party_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare p jsonb := new.party; pg jsonb; m jsonb; s jsonb; hw numeric; hh numeric; need text;
begin
  if not (old.status in ('草稿','退回') and new.status in ('簽核中','待用印')) or new.seal_mode <> '電子' then return new; end if;
  if coalesce(p->>'mode', '') not in ('甲','乙') then raise exception '請先選擇：對方也要電子用印，或只收用印 PDF'; end if;
  if p->>'mode' = '乙' then new.party := '{"mode":"乙"}'; return new; end if;
  if new.vendor_signed then raise exception '對方已先用印，不能再選對方電子用印'; end if;
  if coalesce(p->>'type', '') not in ('法人','自然人') then raise exception '請選擇對方是法人或自然人'; end if;
  if coalesce(length(btrim(p->>'name')), 0) not between 1 and 100 then raise exception '請填對方名稱'; end if;
  if coalesce(btrim(p->>'email'), '') <> '' and not public.contract_email_ok(btrim(p->>'email')) then raise exception '對方 Email 格式不對'; end if;
  select pages into pg from public.contract_files where sha256 = new.file_sha256 and uploader_id = new.applicant_id;
  if pg is null then raise exception '合約檔還沒上傳完成，請重新選檔'; end if;
  if jsonb_typeof(p->'marks') is distinct from 'array' then raise exception '請放對方的用印位置'; end if;
  if jsonb_array_length(p->'marks') > 100 then raise exception '對方的用印位置太多'; end if;
  for m in select * from jsonb_array_elements(p->'marks') loop
    if jsonb_typeof(m) is distinct from 'object' or jsonb_typeof(m->'page') is distinct from 'number' or jsonb_typeof(m->'x_mm') is distinct from 'number' or jsonb_typeof(m->'y_mm') is distinct from 'number'
       or jsonb_typeof(m->'kind') is distinct from 'string' or coalesce(m->>'rotate', '0') not in ('0','90','180','270') or (m->>'page') !~ '^[0-9]{1,4}$' then raise exception '對方的用印位置格式不對'; end if;
    if not (case when p->>'type' = '法人' then m->>'kind' in ('大章','小章') else m->>'kind' = '簽名' end) then raise exception '對方的用印位置和身分不符'; end if;
    select x.w, x.h into hw, hh from (values ('大章', 30, 30), ('小章', 18, 18), ('簽名', 50, 20)) x(k, w, h) where x.k = m->>'kind';
    if coalesce(m->>'rotate', '0') in ('90','270') then select hh, hw into hw, hh; end if;
    s := pg -> ((m->>'page')::int - 1);
    if (m->>'page')::int < 1 or s is null then raise exception '對方的用印位置頁數超出合約檔'; end if;
    if not coalesce((m->>'x_mm')::numeric between hw / 2 - 0.1 and (s->>'w')::numeric - hw / 2 + 0.1 and (m->>'y_mm')::numeric between hh / 2 - 0.1 and (s->>'h')::numeric - hh / 2 + 0.1, false) then
      raise exception '對方的用印位置超出頁面'; end if;
  end loop;
  need := case when p->>'type' = '法人' then '大章' else '簽名' end;
  if not exists (select 1 from jsonb_array_elements(p->'marks') x where x->>'kind' = need) then raise exception '請放對方的%位置', need; end if;
  new.party := jsonb_build_object('mode', '甲', 'type', p->>'type', 'name', btrim(p->>'name'), 'email', coalesce(btrim(p->>'email'), ''), 'marks', p->'marks');
  return new;
end $$;
drop trigger if exists contract_party_guard on public.contracts;
create trigger contract_party_guard before update on public.contracts for each row execute function public.contract_party_guard();

-- 改走紙本（按「廠商已用印」）等離開待廠商用印的情況：連結作廢
create or replace function public.contract_party_close() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if old.status = '待廠商用印' and new.status <> '待廠商用印' then
    update public.contract_parties set status = '已取消', nonce = gen_random_uuid() where contract_id = new.id and status in ('等待','拒簽');
  end if;
  return null;
end $$;
drop trigger if exists contract_party_close on public.contracts;
create trigger contract_party_close after update of status on public.contracts for each row execute function public.contract_party_close();

-- 連結信：有填對方 Email 就寄給對方；不管有沒有填，申請人都收一封（可以自己轉）
create or replace function public.contract_party_mail(p_id bigint) returns void
language plpgsql security definer set search_path = public as $$
declare r public.contract_parties;
begin
  select * into r from public.contract_parties where contract_id = p_id;
  if r.email is not null then insert into public.contract_mails (contract_id, kind, to_email, nonce) values (p_id, 'link', r.email, r.nonce); end if;
  insert into public.contract_mails (contract_id, kind, nonce) values (p_id, 'link_own', r.nonce);
end $$;
-- 誰能拿連結、重產：申請人、管理部、管理員
create or replace function public.contract_party_owner(c public.contracts) returns boolean
language sql stable security definer set search_path = public as $$
  select public.app_user_id() is not null and coalesce(public.contract_visible(c.id), false)
     and (c.applicant_id = public.app_user_id() or coalesce(public.app_role() = 'admin', false) or public.has_duty('contract_admin'))
$$;
create or replace function public.contract_party_link(p_id bigint) returns uuid
language sql stable security definer set search_path = public as $$
  select r.nonce from public.contract_parties r join public.contracts c on c.id = r.contract_id
   where r.contract_id = p_id and r.status = '等待' and r.expires_at > now() and c.status = '待廠商用印' and public.contract_party_owner(c)
$$;
create or replace function public.contract_party_renew(p_id bigint, p_rev int, p_email text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; m text := nullif(btrim(p_email), '');
begin
  c := public.contract_lock(p_id, p_rev);
  if not public.contract_party_owner(c) then raise exception '只有申請人或管理部可以重新產生連結'; end if;
  if c.status <> '待廠商用印' or c.party->>'mode' is distinct from '甲' then raise exception '這份合約現在不能重新產生連結'; end if;
  if m is not null and not public.contract_email_ok(m) then raise exception '對方 Email 格式不對'; end if;
  if (select count(*) from public.contract_mails x where x.contract_id = p_id and x.kind = 'link_own' and x.created_at > now() - interval '1 day') >= 10 then raise exception '今天重產太多次，請明天再試'; end if;
  update public.contract_parties set nonce = gen_random_uuid(), status = '等待', email = m, expires_at = now() + interval '14 days', viewed_at = null, reason = null, signer = null
   where contract_id = p_id and status in ('等待','拒簽');
  if not found then raise exception '這份合約現在不能重新產生連結'; end if;
  update public.contracts set rev = rev + 1, updated_at = now() where id = p_id;
  perform public.contract_party_mail(p_id);
end $$;
create or replace function public.contract_party_sha(p_id bigint) returns text
language sql stable security definer set search_path = public as $$
  select r.sha256 from public.contract_parties r where r.contract_id = p_id and public.contract_visible(p_id)
$$;

-- ── mini 用（只有機器人）──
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
  update public.contracts set status = case when c.vendor_signed or c.party->>'mode' = '乙' then '待歸檔' else '待廠商用印' end, step = null, rev = rev + 1, updated_at = now() where id = p_id;
  if c.party->>'mode' = '甲' then
    insert into public.contract_parties (contract_id, source_sha, email) values (p_id, p_sha, nullif(btrim(c.party->>'email'), ''));
    perform public.contract_party_mail(p_id);
  elsif c.party->>'mode' = '乙' then
    insert into public.contract_mails (contract_id, kind) values (p_id, 'pdf');
  end if;
end $$;
-- 對方打開連結。簽完 30 天內還能下載
create or replace function public.contract_bot_party(p_id bigint, p_nonce uuid) returns jsonb
language plpgsql security definer set search_path = public as $$
declare r public.contract_parties; c public.contracts;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  select * into r from public.contract_parties where contract_id = p_id and nonce = p_nonce;
  if r.contract_id is null or r.status = '已取消' then return null; end if;
  if (case when r.status = '已簽' then r.signed_at + interval '30 days' else r.expires_at end) <= now() then return '{"status":"過期"}'; end if;
  select * into c from public.contracts where id = p_id;
  if r.viewed_at is null and r.status = '等待' then update public.contract_parties set viewed_at = now() where contract_id = p_id; end if;
  return jsonb_build_object('id', c.id, 'no', c.contract_no, 'title', c.title, 'party', c.party - 'email', 'status', r.status, 'expires_at', r.expires_at, 'signed_at', r.signed_at,
    'source_sha', r.source_sha, 'sha256', r.sha256, 'code', (select e.code from public.contract_estamps e where e.contract_id = p_id),
    'open', c.status = '待廠商用印' and r.status = '等待' and (select enabled from public.contract_estamp_settings),
    'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)));
end $$;
create or replace function public.contract_bot_party_lock(p_id bigint, p_nonce uuid) returns public.contracts
language plpgsql security definer set search_path = public as $$
declare c public.contracts; r public.contract_parties;
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  select * into c from public.contracts where id = p_id for update;
  select * into r from public.contract_parties where contract_id = p_id for update;
  if r.contract_id is null or r.nonce is distinct from p_nonce then raise exception '連結已失效，請向對方索取新的連結'; end if;
  if r.status = '已簽' then raise exception '這份合約已經簽署完成'; end if;
  if r.status <> '等待' or c.status <> '待廠商用印' then raise exception '這份合約現在不能簽署'; end if;
  if r.expires_at <= now() then raise exception '連結已過期，請向對方索取新的連結'; end if;
  return c;
end $$;
create or replace function public.contract_bot_party_signed(p_id bigint, p_nonce uuid, p_source text, p_sha text, p_bytes int, p_signer jsonb) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; r public.contract_parties;
begin
  c := public.contract_bot_party_lock(p_id, p_nonce);
  select * into r from public.contract_parties where contract_id = p_id;
  if not coalesce((select enabled from public.contract_estamp_settings), false) then raise exception '電子用印暫停中，請稍後再試'; end if;
  if p_source is distinct from r.source_sha or p_sha is not distinct from r.source_sha or coalesce(p_sha, '') !~ '^[0-9a-f]{64}$' or p_bytes is null
     or coalesce(btrim(p_signer->>'name'), '') = '' then raise exception '簽署結果不完整'; end if;
  update public.contract_parties set status = '已簽', sha256 = p_sha, bytes = p_bytes, signed_at = now(), signer = p_signer where contract_id = p_id;
  -- 沒有登入帳號可以記，操作人欄位放申請人，步驟標 counterparty、內容寫實際簽署人
  insert into public.contract_steps (contract_id, round, step, action, actor_id, checks, comment)
  values (p_id, c.round, 'counterparty', '廠商已用印', c.applicant_id, '{"method":"對方電子用印"}', '對方電子用印：' || left(btrim(p_signer->>'name'), 100));
  update public.contracts set status = '待歸檔', step = null, rev = rev + 1, updated_at = now() where id = p_id;
  if r.email is not null then insert into public.contract_mails (contract_id, kind, to_email, nonce) values (p_id, 'done', r.email, r.nonce); end if;
  insert into public.contract_mails (contract_id, kind) values (p_id, 'done_own');
end $$;
create or replace function public.contract_bot_party_rejected(p_id bigint, p_nonce uuid, p_reason text, p_signer jsonb) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts;
begin
  c := public.contract_bot_party_lock(p_id, p_nonce);
  if coalesce(btrim(p_reason), '') = '' then raise exception '請填拒簽原因'; end if;
  update public.contract_parties set status = '拒簽', reason = left(btrim(p_reason), 500), signer = p_signer where contract_id = p_id;
  update public.contracts set rev = rev + 1, updated_at = now() where id = p_id;
  insert into public.contract_mails (contract_id, kind) values (p_id, 'reject_own');
end $$;
create or replace function public.contract_bot_verify(p_code text) returns jsonb
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  return (select jsonb_build_object('no', c.contract_no, 'at', e.done_at, 'sha256', e.sha256,
      'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)))
      || coalesce((select jsonb_build_object('final', r.sha256, 'final_at', r.signed_at) from public.contract_parties r where r.contract_id = c.id and r.sha256 is not null), '{}')
    from public.contract_estamps e join public.contracts c on c.id = e.contract_id where e.code = p_code and e.sha256 is not null);
end $$;
-- 要寄的信：拿走就先記一次嘗試，失敗隔 5、20、45… 分鐘再試，最多 8 次。連結已換掉或已簽的連結信不寄
create or replace function public.contract_bot_mails() returns jsonb
language plpgsql security definer set search_path = public as $$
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
  select coalesce(jsonb_agg(jsonb_build_object('id', t.id, 'kind', t.kind, 'nonce', t.nonce, 'to', coalesce(t.to_email, case when u.active then u.email end), 'contract_id', c.id, 'no', c.contract_no, 'title', c.title,
      'counterparty', coalesce(c.party->>'name', c.counterparty), 'type', c.party->>'type', 'applicant', u.name, 'applicant_email', case when u.active then u.email end,
      'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)),
      'sha256', coalesce(r.sha256, e.sha256), 'party_email', r.email, 'reason', r.reason, 'expires_at', r.expires_at) order by t.id), '[]') into out
    from t join public.contracts c on c.id = t.contract_id join public.users u on u.id = c.applicant_id
    left join public.contract_estamps e on e.contract_id = c.id left join public.contract_parties r on r.contract_id = c.id;
  return out;
end $$;
create or replace function public.contract_bot_mail_done(p_mail bigint, p_error text default null) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not public.contract_is_bot() then raise exception '沒有權限'; end if;
  update public.contract_mails set sent_at = case when p_error is null then now() end, error = left(p_error, 300) where id = p_mail and sent_at is null;
end $$;

do $$ declare f text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_parties_lock','contract_email_ok','contract_key','contract_save','contract_party_guard','contract_party_close','contract_party_mail','contract_party_owner','contract_party_link','contract_party_renew','contract_party_sha',
     'contract_bot_estamped','contract_bot_party','contract_bot_party_lock','contract_bot_party_signed','contract_bot_party_rejected','contract_bot_verify','contract_bot_mails','contract_bot_mail_done') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_save','contract_party_link','contract_party_renew','contract_party_sha','contract_bot_estamped','contract_bot_party','contract_bot_party_signed','contract_bot_party_rejected','contract_bot_verify','contract_bot_mails','contract_bot_mail_done') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  drop trigger if exists audit_contract_parties on public.contract_parties;
  create trigger audit_contract_parties after insert or update or delete on public.contract_parties for each row execute function public.audit_trigger();
end $$;

commit;
