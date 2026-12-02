-- 合約電子用印：新增「對方印出來蓋章後回傳」（丙）（2026-12-02）
-- 一句話：我方電子用印完成後給對方專屬連結，對方下載 PDF、印出來蓋章，再從同一個連結上傳掃描檔，合約就進入待歸檔，歸檔用對方回傳的檔。
-- 甲＝對方線上蓋章或簽名、乙＝只需要我方用印（用印完就歸檔）、丙＝對方紙本蓋章後上傳。
-- 重寫 contract_party_guard／contract_bot_estamped／contract_party_renew／contract_bot_party，新增 contract_bot_party_uploaded；
-- 寄信多一種 back_own（通知申請人對方已回傳）。接在 20261210000000 之後，可重複執行。甲、乙、紙本不受影響。
begin;

alter table public.contract_mails drop constraint if exists contract_mails_kind_check;
alter table public.contract_mails add constraint contract_mails_kind_check check (kind in ('pdf','link','link_own','done','done_own','reject_own','back_own'));

create or replace function public.contract_party_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare p jsonb := new.party; pg jsonb; m jsonb; s jsonb; hw numeric; hh numeric; need text;
begin
  if not (old.status in ('草稿','退回') and new.status in ('簽核中','待用印')) or new.seal_mode <> '電子' then return new; end if;
  if coalesce(p->>'mode', '') not in ('甲','乙','丙') then raise exception '請先選擇對方用印完成後怎麼做'; end if;
  if p->>'mode' = '乙' then new.party := '{"mode":"乙"}'; return new; end if;
  -- 丙：對方下載我方用印檔，印出來蓋章後，從專屬連結上傳回簽檔
  if p->>'mode' = '丙' then
    if new.vendor_signed then raise exception '對方已先用印，不用再回傳'; end if;
    if coalesce(length(btrim(p->>'name')), 0) not between 1 and 100 then raise exception '請填對方名稱'; end if;
    if coalesce(btrim(p->>'email'), '') <> '' and not public.contract_email_ok(btrim(p->>'email')) then raise exception '對方 Email 格式不對'; end if;
    new.party := jsonb_build_object('mode', '丙', 'name', btrim(p->>'name'), 'email', coalesce(btrim(p->>'email'), ''));
    return new;
  end if;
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
  if c.party->>'mode' in ('甲','丙') then
    insert into public.contract_parties (contract_id, source_sha, email) values (p_id, p_sha, nullif(btrim(c.party->>'email'), ''));
    perform public.contract_party_mail(p_id);
  elsif c.party->>'mode' = '乙' then
    insert into public.contract_mails (contract_id, kind) values (p_id, 'pdf');
  end if;
end $$;

create or replace function public.contract_party_renew(p_id bigint, p_rev int, p_email text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; m text := nullif(btrim(p_email), '');
begin
  c := public.contract_lock(p_id, p_rev);
  if not public.contract_party_owner(c) then raise exception '只有申請人或管理部可以重新產生連結'; end if;
  if c.status <> '待廠商用印' or coalesce(c.party->>'mode', '') not in ('甲','丙') then raise exception '這份合約現在不能重新產生連結'; end if;
  if m is not null and not public.contract_email_ok(m) then raise exception '對方 Email 格式不對'; end if;
  if (select count(*) from public.contract_mails x where x.contract_id = p_id and x.kind = 'link_own' and x.created_at > now() - interval '1 day') >= 10 then raise exception '今天重產太多次，請明天再試'; end if;
  update public.contract_parties set nonce = gen_random_uuid(), status = '等待', email = m, expires_at = now() + interval '14 days', viewed_at = null, reason = null, signer = null
   where contract_id = p_id and status in ('等待','拒簽');
  if not found then raise exception '這份合約現在不能重新產生連結'; end if;
  update public.contracts set rev = rev + 1, updated_at = now() where id = p_id;
  perform public.contract_party_mail(p_id);
end $$;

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
    'open', c.status = '待廠商用印' and r.status = '等待' and (c.party->>'mode' = '丙' or coalesce((select enabled from public.contract_estamp_settings), false)),   -- 丙只是上傳掃描檔，不受電子用印開關影響
    'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)));
end $$;

-- 對方上傳回簽檔（mini 存好檔後呼叫）
create or replace function public.contract_bot_party_uploaded(p_id bigint, p_nonce uuid, p_source text, p_sha text, p_bytes int, p_signer jsonb) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; r public.contract_parties;
begin
  c := public.contract_bot_party_lock(p_id, p_nonce);
  if c.party->>'mode' is distinct from '丙' then raise exception '這份合約不是用上傳回簽檔'; end if;
  select * into r from public.contract_parties where contract_id = p_id;
  if p_source is distinct from r.source_sha or p_sha is not distinct from r.source_sha or coalesce(p_sha, '') !~ '^[0-9a-f]{64}$' or p_bytes is null
     or coalesce(btrim(p_signer->>'name'), '') = '' then raise exception '回傳的檔案不完整'; end if;
  update public.contract_parties set status = '已簽', sha256 = p_sha, bytes = p_bytes, signed_at = now(), signer = p_signer where contract_id = p_id;
  insert into public.contract_steps (contract_id, round, step, action, actor_id, checks, comment)
  values (p_id, c.round, 'counterparty', '廠商已用印', c.applicant_id, '{"method":"對方上傳回簽檔"}', '對方上傳回簽檔：' || left(btrim(p_signer->>'name'), 100));
  update public.contracts set status = '待歸檔', step = null, rev = rev + 1, updated_at = now() where id = p_id;
  insert into public.contract_mails (contract_id, kind) values (p_id, 'back_own');
end $$;

do $$ declare f text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_party_guard','contract_bot_estamped','contract_party_renew','contract_bot_party','contract_bot_party_uploaded') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in
    ('contract_bot_estamped','contract_party_renew','contract_bot_party','contract_bot_party_uploaded') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
end $$;

commit;
