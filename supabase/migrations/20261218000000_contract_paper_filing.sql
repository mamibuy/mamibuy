-- 紙本歸檔：行政填鐵櫃位置才結案（2026-12-07）
-- 一句話：紙本合約上傳掃描檔進 NAS 後變「待紙本歸檔」，申請人列印用印單和紙本合約一起交給行政；
--         行政（管理部職務）收到後填鐵櫃位置，才變已簽收／已歸檔，這時才寄【已歸檔】信。
-- - 新欄位 contracts.paper_location（鐵櫃位置）、新狀態「待紙本歸檔」、新動作「紙本歸檔」
-- - 待紙本歸檔時：管理部的「待我處理」出現，並寄【用印審核】…｜請紙本歸檔（填鐵櫃位置）通知信
-- - 登記表「歸檔位置」有鐵櫃就寫鐵櫃，沒有寫 NAS 路徑
-- 接在 20261217000000 之後，可重複執行。
begin;

alter table public.contracts add column if not exists paper_location text;
alter table public.contracts drop constraint if exists contracts_paper_location_check;
alter table public.contracts add constraint contracts_paper_location_check check (paper_location is null or length(paper_location) <= 100);
alter table public.contract_steps drop constraint if exists contract_steps_action_check;
alter table public.contract_steps add constraint contract_steps_action_check check (action in ('送出','重送','核准','退回','送律師','用印','廠商已用印','歸檔','紙本歸檔','簽收','作廢','注銷','撤回'));
alter table public.contracts drop constraint if exists contracts_status_check;
alter table public.contracts add constraint contracts_status_check check (status in ('草稿','簽核中','律師審閱中','退回','待用印','待廠商用印','待歸檔','待紙本歸檔','已歸檔','已簽收','作廢','已注銷'));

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
    -- 紙本：掃描檔進 NAS 後，等行政收到紙本、填鐵櫃位置才結案；電子：直接結案（申請人自己上傳就不用再簽收）
    st := case when c.seal_mode = '紙本' then '待紙本歸檔' when me then '已簽收' else '已歸檔' end;
  elsif p_action = '紙本歸檔' then
    -- 行政收到紙本合約和用印單，放進卷宗，填鐵櫃位置
    if c.status <> '待紙本歸檔' then raise exception '這份合約現在不是待紙本歸檔'; end if;
    if not adm then raise exception '只有管理部可以填鐵櫃位置'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '請填鐵櫃位置'; end if;
    if length(btrim(p_text)) > 100 then raise exception '鐵櫃位置太長（100 字以內）'; end if;
    -- 申請人自己上傳的就直接結案；管理部代傳的，申請人之後還要簽收
    st := case when exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.action = '歸檔' and x.actor_id = c.applicant_id and x.behalf_id is null) then '已簽收' else '已歸檔' end;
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
    paper_location = case when p_action = '紙本歸檔' then btrim(p_text) else paper_location end,
    rev = rev + 1, updated_at = now() where id = c.id;
  perform public.contract_log(c, case when p_action = '紙本歸檔' then 'contract_admin' when me and (p_action <> '歸檔' or c.seal_mode = '紙本') then 'applicant' else 'contract_admin' end, p_action, null, bh, '{}', p_text);
  -- 歸檔完成：寄信給申請人（NAS 位置、合約頁連結、附歸檔的 PDF）
  if st in ('已歸檔','已簽收') and p_action in ('歸檔','紙本歸檔') then insert into public.contract_mails (contract_id, kind) values (c.id, 'archived'); end if;
end $$;
revoke all on function public.contract_finish(bigint, integer, text, text) from public, anon;
grant execute on function public.contract_finish(bigint, integer, text, text) to authenticated;

create or replace function public.contract_todo() returns table(contract_id bigint, task text, seal_id bigint)
language sql stable security definer set search_path = public as $$
  select c.id, 'sign', null::bigint from public.contracts c
   where c.status in ('簽核中','律師審閱中') and public.contract_can_sign(c)
  union all
  select c.id, 'stamp', s from public.contracts c, unnest(c.seal_ids) s
   where c.status = '待用印' and public.has_duty('seal_keeper', null, s)
     and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = s)
  union all
  -- 紙本：申請人上傳收回的合約；電子：管理部歸檔
  select c.id, 'archive', null from public.contracts c
   where (c.seal_mode = '紙本' and c.status in ('待廠商用印','待歸檔') and c.applicant_id = public.app_user_id())
      or (c.seal_mode <> '紙本' and c.status = '待歸檔' and public.has_duty('contract_admin'))
  union all
  -- 紙本：行政收紙本、填鐵櫃位置
  select c.id, 'paper', null from public.contracts c where c.status = '待紙本歸檔' and public.has_duty('contract_admin')
$$;
revoke all on function public.contract_todo() from public, anon;
grant execute on function public.contract_todo() to authenticated;

create or replace function public.contract_holders(c public.contracts) returns table(user_id bigint, email text, note text)
language sql stable security definer set search_path = public as $$
  with h as (
    select public.contract_head(c) uid, null::bigint duty_id
     where c.status in ('簽核中','律師審閱中') and c.step = 'dept_head' and public.contract_head(c) is not null
    union all
    select d.user_id, d.id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where c.status in ('簽核中','律師審閱中') and d.duty = c.step and (d.dept_id is null or d.dept_id = c.dept_id)
       and not (c.step = 'dept_head' and public.contract_head(c) is not null)
    union all
    select d.user_id, d.id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where c.status = '待用印' and d.duty = 'seal_keeper' and d.seal_id = any(c.seal_ids)
       and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = d.seal_id)
    union all
    select d.user_id, d.id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where c.status = '待紙本歸檔' and d.duty = 'contract_admin'),
  p as (
    select uid from h
    union select g.delegate_id from h join public.duty_delegates g on g.duty_id = h.duty_id
     where (now() at time zone 'Asia/Taipei')::date between g.starts_on and g.ends_on)
  select u.id, u.email,
         case when c.status = '待用印' then '用印' when c.status = '待紙本歸檔' then '紙本歸檔（填鐵櫃位置）'
              else coalesce((select x.l from (values ('dept_head','部門主管'),('contract_finance','財會'),('contract_admin','管理部'),('chairman','董事長')) x(k, l) where x.k = c.step), '') || '簽核' end
    from p join public.users u on u.id = p.uid and u.active is true
$$;
revoke all on function public.contract_holders(public.contracts) from public, anon;

create or replace function public.contract_notify() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if new.status in ('簽核中','待用印','待紙本歸檔')
     and (old.status is distinct from new.status or old.step is distinct from new.step or old.round is distinct from new.round)
     and not (old.status = '律師審閱中' and new.status = '簽核中' and old.step = new.step) then
    insert into public.contract_mails (contract_id, kind, to_email, note)
    select distinct new.id, 'todo', h.email, h.note from public.contract_holders(new) h
     where h.user_id is distinct from public.app_user_id() and coalesce(h.email, '') <> '';
  end if;
  return null;
end $$;
revoke all on function public.contract_notify() from public, anon, authenticated;
drop trigger if exists contract_notify on public.contracts;
create trigger contract_notify after update of status, step, round on public.contracts for each row execute function public.contract_notify();

CREATE OR REPLACE FUNCTION public.contract_visible(p_id bigint)
 RETURNS boolean
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
  select exists (
    select 1 from public.contracts c
     where c.id = p_id and public.app_user_id() is not null and (
       c.applicant_id = public.app_user_id()
       or (c.status <> '草稿' and (
            coalesce(public.app_role() = 'admin', false)
            or public.has_duty('contract_admin')
            or (c.status in ('簽核中','律師審閱中') and public.contract_can_sign(c))
            or (c.status in ('待用印','待廠商用印','待歸檔','待紙本歸檔','已歸檔','已簽收')
                and exists (select 1 from unnest(c.seal_ids) s where public.has_duty('seal_keeper', null, s)))
            or exists (select 1 from public.contract_steps x
                        where x.contract_id = c.id and public.app_user_id() in (x.actor_id, x.behalf_id))))))
$function$;

CREATE OR REPLACE FUNCTION public.contract_register_data(c contracts)
 RETURNS jsonb
 LANGUAGE sql
 STABLE SECURITY DEFINER
 SET search_path TO 'public'
AS $function$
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
    'stamped_on', case when c.status in ('待廠商用印','待歸檔','待紙本歸檔','已歸檔','已簽收','已注銷') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'sent_on', case when c.status in ('待用印','待廠商用印','待歸檔','待紙本歸檔','已歸檔','已簽收','已注銷') then
        coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '核准') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), '') else '' end,
    'returned_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '廠商已用印') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'archived_on', coalesce(to_char((select max(s.at) from public.contract_steps s where s.contract_id = c.id and s.action = '歸檔') at time zone 'Asia/Taipei', 'YYYY/MM/DD'), ''),
    'location', coalesce(nullif(c.paper_location, ''), c.location, ''))  -- 有鐵櫃位置就寫鐵櫃，沒有寫 NAS
$function$;

commit;
