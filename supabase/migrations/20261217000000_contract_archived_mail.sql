-- 歸檔完成信（2026-12-07）
-- 一句話：合約歸檔後寄「【已歸檔】」信給申請人：NAS 資料夾與檔名、合約頁連結，附歸檔完成的 PDF（含用印單封面）。
-- - contract_finish 歸檔時排一封 archived 信；contract_bot_mails 多帶 location（NAS 路徑），主機從 NAS 讀檔附上。
-- 接在 20261216000000 之後，可重複執行。
begin;

alter table public.contract_mails drop constraint if exists contract_mails_kind_check;
alter table public.contract_mails add constraint contract_mails_kind_check check (kind in ('pdf','link','link_own','done','done_own','reject_own','back_own','stamped_own','todo','archived'));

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
  -- 歸檔完成：寄信給申請人（NAS 位置、合約頁連結、附歸檔的 PDF）
  if p_action = '歸檔' then insert into public.contract_mails (contract_id, kind) values (c.id, 'archived'); end if;
end $$;
revoke all on function public.contract_finish(bigint, integer, text, text) from public, anon;
grant execute on function public.contract_finish(bigint, integer, text, text) to authenticated;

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
      'sha256', coalesce(r.sha256, e.sha256), 'party_email', r.email, 'reason', r.reason, 'expires_at', r.expires_at, 'note', t.note, 'dept', (select dp.name from public.departments dp where dp.id = c.dept_id), 'summary', c.summary, 'location', c.location) order by t.id), '[]') into out
    from t join public.contracts c on c.id = t.contract_id join public.users u on u.id = c.applicant_id
    left join public.contract_estamps e on e.contract_id = c.id left join public.contract_parties r on r.contract_id = c.id;
  return out;
end $function$;

commit;
