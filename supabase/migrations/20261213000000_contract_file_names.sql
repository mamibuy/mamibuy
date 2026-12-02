-- 附件與下載檔名跟 NAS 一樣（2026-12-03）
-- 一句話：寄信和對方頁面多帶歸檔流水號、對象（合約上的對象欄）、對方是否先用印，檔名變成「流水號-編號-名稱-對象_我方用印／雙方用印.pdf」。
-- 重寫 contract_bot_party、contract_bot_mails，只多回傳欄位、邏輯不變。接在 20261212000000 之後，可重複執行。
begin;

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
    'archive', c.archive_no, 'who', c.counterparty,   -- 下載檔名跟 NAS 一樣：流水號-編號-名稱-對象
    'source_sha', r.source_sha, 'sha256', r.sha256, 'code', (select e.code from public.contract_estamps e where e.contract_id = p_id),
    'open', c.status = '待廠商用印' and r.status = '等待' and (c.party->>'mode' = '丙' or coalesce((select enabled from public.contract_estamp_settings), false)),   -- 丙只是上傳掃描檔，不受電子用印開關影響
    'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)));
end $$;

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
  select coalesce(jsonb_agg(jsonb_build_object('id', t.id, 'kind', t.kind, 'nonce', t.nonce, 'to', coalesce(t.to_email, case when u.active then u.email end), 'contract_id', c.id, 'no', c.contract_no, 'archive', c.archive_no, 'who', c.counterparty, 'vendor', c.vendor_signed, 'title', c.title,
      'counterparty', coalesce(c.party->>'name', c.counterparty), 'type', c.party->>'type', 'applicant', u.name, 'applicant_email', case when u.active then u.email end,
      'company', (select string_agg(coalesce(k.full_name, k.short_name), '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)),
      'sha256', coalesce(r.sha256, e.sha256), 'party_email', r.email, 'reason', r.reason, 'expires_at', r.expires_at) order by t.id), '[]') into out
    from t join public.contracts c on c.id = t.contract_id join public.users u on u.id = c.applicant_id
    left join public.contract_estamps e on e.contract_id = c.id left join public.contract_parties r on r.contract_id = c.id;
  return out;
end $$;

do $$ declare f text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in ('contract_bot_party','contract_bot_mails') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
    execute format('grant execute on function %s to authenticated', f);
  end loop;
end $$;

commit;
