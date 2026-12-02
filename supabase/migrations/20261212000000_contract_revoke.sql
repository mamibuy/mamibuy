-- 合約注銷（2026-12-02）
-- 一句話：蓋過章但不要了的合約（測試、簽錯、對方反悔），申請人或管理部寫原因後按「注銷」，狀態變「已注銷」，不歸檔；
--         登記表的進度改成已注銷，用印與送印日期保留；合約編號、流水號保留不重用；對方的簽署／上傳連結自動失效。
-- 還沒蓋章的照舊用「作廢」；已歸檔的不能注銷。接在 20261211000000 之後，可重複執行。
begin;

alter table public.contracts drop constraint if exists contracts_status_check;
alter table public.contracts add constraint contracts_status_check check (status in
  ('草稿','簽核中','律師審閱中','退回','待用印','待廠商用印','待歸檔','已歸檔','已簽收','作廢','已注銷'));
alter table public.contract_steps drop constraint if exists contract_steps_action_check;
alter table public.contract_steps add constraint contract_steps_action_check check (action in
  ('送出','重送','核准','退回','送律師','用印','廠商已用印','歸檔','簽收','作廢','注銷'));

create or replace function public.contract_finish(p_id bigint, p_rev int, p_action text, p_text text default null) returns void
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
    if c.status <> '待歸檔' or not adm then raise exception '只有管理部可以歸檔'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '請填歸檔位置'; end if;
    st := '已歸檔';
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
  perform public.contract_log(c, case when me and p_action <> '歸檔' then 'applicant' else 'contract_admin' end, p_action, null, bh, '{}', p_text);
end $$;

create or replace function public.contract_register_data(c public.contracts) returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object(
    'date', coalesce(to_char(public.contract_submit_date(c.id), 'YYYY/MM/DD'), ''),
    'applicant', (select u.name from public.users u where u.id = c.applicant_id),
    'company', coalesce((select string_agg(k.short_name, '、' order by k.sort) from public.companies k where k.id = any(c.company_ids)), ''),
    'title', c.title, 'counterparty', coalesce(c.counterparty, ''), 'kind', c.kind,
    'starts_on', coalesce(to_char(c.starts_on, 'YYYY/MM/DD'), ''),
    'ends_on', case when c.ends_on = date '9999-12-31' then '永久' else coalesce(to_char(c.ends_on, 'YYYY/MM/DD'), '') end,
    'period', coalesce(to_char(c.starts_on, 'YYYY/MM/DD') || '～' || case when c.ends_on = date '9999-12-31' then '永久' else to_char(c.ends_on, 'YYYY/MM/DD') end, ''),
    'summary', coalesce(c.summary, ''), 'copies', c.copies::text,
    'big_seal',   case when exists (select 1 from public.seals x where x.id = any(c.seal_ids) and x.kind = '大章') then 'V' else '' end,
    'small_seal', case when exists (select 1 from public.seals x where x.id = any(c.seal_ids) and x.kind = '小章') then 'V' else '' end,
    'status', c.status,
    'stamped_on', case when c.status in ('待廠商用印','待歸檔','已歸檔','已簽收','已注銷') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'sent_on', case when c.status in ('待用印','待廠商用印','待歸檔','已歸檔','已簽收','已注銷') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '核准') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'returned_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '廠商已用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'archived_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '歸檔') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'location', coalesce(c.location, ''))
$$;

do $$ declare f text; begin
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in ('contract_finish','contract_register_data') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace and proname in ('contract_finish') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
end $$;

commit;
