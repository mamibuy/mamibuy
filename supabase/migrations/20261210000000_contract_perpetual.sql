-- 永久合約
-- 一句話：期間迄存 9999-12-31 代表永久合約（沒有結束日期），登記表的「期間迄」「期間」改寫「永久」。可以重複執行。
-- 前置：20261203000000_contract_phase2b_register.sql
-- 送出、簽核、存檔的函式不用改：期間迄照常必填，畫面勾「永久合約」時自動填 9999-12-31

begin;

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
    'stamped_on', case when c.status in ('待廠商用印','待歸檔','已歸檔','已簽收') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'sent_on', case when c.status in ('待用印','待廠商用印','待歸檔','已歸檔','已簽收') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '核准') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'returned_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '廠商已用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'archived_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '歸檔') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'location', coalesce(c.location, ''))
$$;
revoke all on function public.contract_register_data(public.contracts) from public, anon, authenticated;

commit;
