-- 2026-11-30 合約用印 第 2A 期：申請、簽核、紙本用印、廠商用印、歸檔、簽收
-- 一句話：只新增 contracts、contract_steps 兩張表與函式，不改既有的表。可以重複執行。
-- 前置：20261130000000_contract_phase1.sql
--
-- 登入者對兩張表只有「讀」；所有異動都走 contract_* 函式，每次都要帶目前版號 rev（擋重複點擊、擋簽到別人剛改過的內容）。
-- 編號不在這裡產生：由 mini 對過登記表後呼叫 contract_assign_no（service_role），沒有編號不能用印。
-- 檔案本體不進資料庫，這裡只記檔名與 SHA-256。

begin;

create table if not exists public.contracts (
  id            bigint generated always as identity primary key,
  contract_no   text unique,
  archive_no    text,
  applicant_id  bigint not null references public.users(id) on delete restrict,
  dept_id       bigint not null references public.departments(id) on delete restrict,
  company_ids   bigint[] not null default '{}',
  seal_ids      bigint[] not null default '{}',
  kind          text not null default '非制式' check (kind in ('制式','非制式')),
  seal_mode     text not null default '紙本'   check (seal_mode in ('紙本','電子')),
  vendor_signed boolean not null default false,   -- 對方已先用印
  title         text not null check (btrim(title) <> ''),
  counterparty  text,
  starts_on     date,
  ends_on       date,
  summary       text,
  copies        int not null default 1 check (copies between 1 and 99),
  is_final      boolean not null default false,
  file_name     text,
  file_sha256   text check (file_sha256 is null or file_sha256 ~ '^[0-9a-f]{64}$'),
  marks         jsonb not null default '[]' check (jsonb_typeof(marks) = 'array'),
  status        text not null default '草稿' check (status in
                ('草稿','簽核中','律師審閱中','退回','待用印','待廠商用印','待歸檔','已歸檔','已簽收','作廢')),
  step          text,                              -- 現在輪到哪一關（職務代碼）；退回時＝退回的那一關
  route         text[] not null default '{}',
  round         int not null default 0,
  submitted_key jsonb,                             -- 送出當下的關鍵內容，退回後比對要不要重跑
  location      text,
  rev           int not null default 1,
  created_at    timestamptz not null default now(),
  updated_at    timestamptz not null default now(),
  check (starts_on is null or ends_on is null or ends_on >= starts_on)
);
create index if not exists contracts_applicant_idx on public.contracts(applicant_id);
create index if not exists contracts_status_idx on public.contracts(status);

create table if not exists public.contract_steps (
  id           bigint generated always as identity primary key,
  contract_id  bigint not null references public.contracts(id) on delete restrict,
  round        int not null,
  step         text not null,
  action       text not null check (action in ('送出','重送','核准','退回','送律師','用印','廠商已用印','歸檔','簽收','作廢')),
  seal_id      bigint references public.seals(id) on delete restrict,
  actor_id     bigint not null references public.users(id) on delete restrict,
  behalf_id    bigint references public.users(id) on delete restrict,   -- 代理誰
  is_self      boolean not null default false,                            -- 申請人本人簽核
  checks       jsonb not null default '{}',
  comment      text,
  at           timestamptz not null default now()
);
create index if not exists contract_steps_contract_idx on public.contract_steps(contract_id);
-- 同一輪同一顆章只能蓋一次
create unique index if not exists contract_steps_one_stamp on public.contract_steps(contract_id, round, seal_id) where action = '用印';

-- ── 小工具（不開放前端呼叫）──
-- 這個職務（範圍）有沒有啟用中的人
create or replace function public.contract_has_holder(p_duty text, p_dept bigint, p_seal bigint) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
                  where d.duty = p_duty and (d.dept_id is null or d.dept_id = p_dept) and (d.seal_id is null or d.seal_id = p_seal))
$$;
-- 用代理身分簽時，回傳被代理的人；本人有職務就是空的
create or replace function public.contract_behalf(p_duty text, p_dept bigint, p_seal bigint) returns bigint
language sql stable security definer set search_path = public as $$
  with m as (
    select d.id, d.user_id from public.user_duties d join public.users u on u.id = d.user_id and u.active is true
     where d.duty = p_duty and (d.dept_id is null or d.dept_id = p_dept) and (d.seal_id is null or d.seal_id = p_seal))
  select case when exists (select 1 from m where user_id = public.app_user_id()) then null
    else (select m.user_id from m join public.duty_delegates g on g.duty_id = m.id
           where g.delegate_id = public.app_user_id()
             and (now() at time zone 'Asia/Taipei')::date between g.starts_on and g.ends_on order by m.id limit 1) end
$$;
-- 退回後這些有變就從部門主管重跑；只有合約名稱、摘要不算
create or replace function public.contract_key(c public.contracts) returns jsonb
language sql stable set search_path = public as $$
  select jsonb_build_object('company', c.company_ids, 'seal', c.seal_ids, 'kind', c.kind, 'mode', c.seal_mode,
    'vendor', c.vendor_signed, 'who', c.counterparty, 'from', c.starts_on, 'to', c.ends_on, 'copies', c.copies,
    'file', c.file_sha256, 'marks', c.marks)
$$;
-- 鎖住一筆並核對版號；看不到的一律說找不到
create or replace function public.contract_lock(p_id bigint, p_rev int) returns public.contracts
language plpgsql security definer set search_path = public as $$
declare c public.contracts;
begin
  if public.app_user_id() is null then raise exception '帳號已停用或不存在'; end if;
  if not coalesce(public.contract_visible(p_id), false) then raise exception '找不到這份合約'; end if;
  select * into c from public.contracts where id = p_id for update;
  if c.rev is distinct from p_rev then raise exception '這份合約剛剛有更新，請重新整理再操作'; end if;
  return c;
end $$;
create or replace function public.contract_log(c public.contracts, p_step text, p_action text, p_seal bigint default null,
  p_behalf bigint default null, p_checks jsonb default '{}', p_comment text default null) returns void
language sql security definer set search_path = public as $$
  insert into public.contract_steps (contract_id, round, step, action, seal_id, actor_id, behalf_id, is_self, checks, comment)
  values (c.id, c.round, p_step, p_action, p_seal, public.app_user_id(), p_behalf,
          p_action in ('核准','退回','送律師','用印') and c.applicant_id = public.app_user_id(),
          coalesce(p_checks, '{}'), nullif(btrim(p_comment), ''))
$$;

-- ── 誰看得到 ──
create or replace function public.contract_visible(p_id bigint) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (
    select 1 from public.contracts c
     where c.id = p_id and public.app_user_id() is not null and (
       c.applicant_id = public.app_user_id()
       or (c.status <> '草稿' and (
            coalesce(public.app_role() = 'admin', false)
            or public.has_duty('contract_admin')
            or (c.status in ('簽核中','律師審閱中') and public.has_duty(c.step, c.dept_id))
            or (c.status in ('待用印','待廠商用印','待歸檔','已歸檔','已簽收')
                and exists (select 1 from unnest(c.seal_ids) s where public.has_duty('seal_keeper', null, s)))
            or exists (select 1 from public.contract_steps x
                        where x.contract_id = c.id and public.app_user_id() in (x.actor_id, x.behalf_id))))))
$$;

-- ── 存草稿／退回後修改（只有申請人）──
create or replace function public.contract_save(p_id bigint, p_rev int, p jsonb) returns bigint
language plpgsql security definer set search_path = public as $$
declare c public.contracts; uid bigint := public.app_user_id(); v_dept bigint; v_co bigint[]; v_seal bigint[];
begin
  if uid is null then raise exception '帳號已停用或不存在'; end if;
  select coalesce(array_agg(distinct x::bigint order by x::bigint), '{}') into v_co   from jsonb_array_elements_text(coalesce(p->'company_ids','[]')) x;
  select coalesce(array_agg(distinct x::bigint order by x::bigint), '{}') into v_seal from jsonb_array_elements_text(coalesce(p->'seal_ids','[]')) x;
  if exists (select 1 from unnest(v_co) i where not exists (select 1 from public.companies k where k.id = i and k.seal_enabled)) then
    raise exception '選到沒有開放用印的公司'; end if;
  if exists (select 1 from unnest(v_seal) i where not exists (select 1 from public.seals s where s.id = i and s.active and s.company_id = any(v_co))) then
    raise exception '選到的印章不屬於這家公司，或已停用'; end if;

  if p_id is null then
    select dept_id into v_dept from public.user_departments where user_id = uid;
    if v_dept is null then raise exception '你的帳號還沒有指定部門，請找管理員設定'; end if;
    insert into public.contracts (applicant_id, dept_id, title) values (uid, v_dept, p->>'title') returning * into c;
  else
    c := public.contract_lock(p_id, p_rev);
    if c.applicant_id is distinct from uid or c.status not in ('草稿','退回') then raise exception '只有申請人能改草稿或退回的合約'; end if;
  end if;
  update public.contracts set
    title = p->>'title', counterparty = nullif(btrim(p->>'counterparty'),''), summary = nullif(btrim(p->>'summary'),''),
    starts_on = nullif(p->>'starts_on','')::date, ends_on = nullif(p->>'ends_on','')::date,
    company_ids = v_co, seal_ids = v_seal, kind = coalesce(p->>'kind','非制式'), seal_mode = coalesce(p->>'seal_mode','紙本'),
    vendor_signed = coalesce((p->>'vendor_signed')::boolean, false), copies = coalesce(nullif(p->>'copies','')::int, 1),
    is_final = coalesce((p->>'is_final')::boolean, false), file_name = nullif(p->>'file_name',''),
    file_sha256 = nullif(p->>'file_sha256',''), marks = coalesce(p->'marks','[]'),
    rev = rev + 1, updated_at = now()
  where id = c.id;
  return c.id;
end $$;

-- ── 送出／重送 ──
create or replace function public.contract_submit(p_id bigint, p_rev int) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; k jsonb; s text; again boolean; r text[];
begin
  c := public.contract_lock(p_id, p_rev);
  if c.applicant_id is distinct from public.app_user_id() or c.status not in ('草稿','退回') then raise exception '這份合約現在不能送出'; end if;
  if c.seal_mode = '電子' then raise exception '電子套印還沒開放，請先選紙本用印'; end if;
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

-- ── 簽核：核准／退回／送律師 ──
create or replace function public.contract_act(p_id bigint, p_rev int, p_action text, p_checks jsonb default '{}', p_comment text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; k jsonb := coalesce(p_checks, '{}'); i int; nxt text; s text; bh bigint; sl bigint;
begin
  c := public.contract_lock(p_id, p_rev);
  -- 保管人在還沒蓋任何一顆章之前也可以退回
  if c.status = '待用印' and p_action = '退回' then
    select x into sl from unnest(c.seal_ids) x where public.has_duty('seal_keeper', null, x) limit 1;
    if sl is null then raise exception '只有印章保管人可以退回'; end if;
    if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印') then
      raise exception '已經蓋過章，不能退回'; end if;
    if coalesce(btrim(p_comment), '') = '' then raise exception '退回要寫原因'; end if;
    update public.contracts set status = '退回', is_final = false, rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, 'seal_keeper', '退回', null, public.contract_behalf('seal_keeper', null, sl), k, p_comment);
    return;
  end if;
  if c.status not in ('簽核中','律師審閱中') then raise exception '這份合約現在不在簽核中'; end if;
  if not public.has_duty(c.step, c.dept_id) then raise exception '現在不是輪到你簽'; end if;
  bh := public.contract_behalf(c.step, c.dept_id, null);

  if p_action = '退回' then
    if coalesce(btrim(p_comment), '') = '' then raise exception '退回要寫原因'; end if;
    update public.contracts set status = '退回', is_final = false, rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, c.step, '退回', null, bh, k, p_comment);
    return;
  elsif p_action = '送律師' then
    if c.step <> 'dept_head' or c.status <> '簽核中' then raise exception '只有部門主管關卡可以送律師'; end if;
    update public.contracts set status = '律師審閱中', rev = rev + 1, updated_at = now() where id = c.id;
    perform public.contract_log(c, c.step, '送律師', null, bh, k, p_comment);
    return;
  elsif p_action is distinct from '核准' then raise exception '不認得的動作'; end if;

  if c.step = 'dept_head' then
    if k->>'mode_ok' is distinct from 'true' then raise exception '請確認用印方式'; end if;
    if c.status = '律師審閱中' and coalesce(k->>'lawyer_back', '') !~ '^\d{4}-\d{2}-\d{2}$' then raise exception '請填律師發還日期'; end if;
    if c.kind = '非制式' and coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
    if c.kind = '制式' then
      c.route := array['dept_head']
        || case when coalesce(k->>'send_finance','') = 'true' then array['contract_finance'] else '{}'::text[] end
        || array['contract_admin']
        || case when coalesce(k->>'send_chairman','') = 'true' then array['chairman'] else '{}'::text[] end;
    end if;
  elsif c.step = 'contract_finance' then
    if coalesce(k->>'kind', '') not in ('略','付款','收款') then raise exception '請選略／付款／收款'; end if;
  elsif c.step = 'contract_admin' then
    if k->>'period_ok' is distinct from 'true' then raise exception '請確認合約期間'; end if;
    if c.kind = '非制式' and coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
  elsif c.step = 'chairman' then
    if coalesce(k->>'violation', '') not in ('無','已修正') then raise exception '請選違約條款：無／已修正'; end if;
  end if;

  i := array_position(c.route, c.step);
  if i is null then raise exception '簽核路線有問題，請找管理員'; end if;
  foreach s in array c.route[i+1:] loop
    if not public.contract_has_holder(s, c.dept_id, null) then raise exception '後面的關卡還沒指定簽核人，請找管理員設定'; end if;
  end loop;
  nxt := c.route[i+1];
  perform public.contract_log(c, c.step, '核准', null, bh, k, p_comment);
  update public.contracts set route = c.route, step = coalesce(nxt, 'seal_keeper'),
    status = case when nxt is null then '待用印' else '簽核中' end, rev = rev + 1, updated_at = now() where id = c.id;
end $$;

-- ── 紙本用印（一顆章一次，只有保管人）──
create or replace function public.contract_stamp(p_id bigint, p_rev int, p_seal bigint) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; done boolean;
begin
  c := public.contract_lock(p_id, p_rev);
  if c.status <> '待用印' then raise exception '這份合約現在不能用印'; end if;
  if not coalesce(p_seal = any(c.seal_ids), false) then raise exception '這份合約沒有用到這顆章'; end if;
  if not public.has_duty('seal_keeper', null, p_seal) then raise exception '只有這顆章的保管人可以用印'; end if;
  if c.seal_mode <> '紙本' then raise exception '電子套印還沒開放'; end if;
  if c.contract_no is null then raise exception '還沒取得合約編號，不能用印'; end if;
  if exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = p_seal) then
    raise exception '這顆章已經蓋過了'; end if;
  perform public.contract_log(c, 'seal_keeper', '用印', p_seal, public.contract_behalf('seal_keeper', null, p_seal));
  select not exists (select 1 from unnest(c.seal_ids) i where not exists (
    select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = i)) into done;
  update public.contracts set status = case when not done then '待用印' when c.vendor_signed then '待歸檔' else '待廠商用印' end,
    step = case when done then null else c.step end, rev = rev + 1, updated_at = now() where id = c.id;
end $$;

-- ── 用印後：廠商已用印、歸檔、簽收、作廢 ──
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
  else raise exception '不認得的動作'; end if;
  update public.contracts set status = st, step = null, location = case when p_action = '歸檔' then btrim(p_text) else location end,
    rev = rev + 1, updated_at = now() where id = c.id;
  perform public.contract_log(c, case when me and p_action <> '歸檔' then 'applicant' else 'contract_admin' end, p_action, null, bh, '{}', p_text);
end $$;

-- ── mini 取號後寫回（只有 service_role）；號碼一旦給了不能改，不動 rev，簽核中的人不會被打斷 ──
create or replace function public.contract_assign_no(p_id bigint, p_no text, p_archive text default null) returns void
language plpgsql security definer set search_path = public as $$
declare c public.contracts; v_code text;
begin
  select * into c from public.contracts where id = p_id for update;
  if c.id is null or c.status = '草稿' then raise exception '合約不存在或還沒送出'; end if;
  select code into v_code from public.departments where id = c.dept_id;
  if coalesce(p_no, '') !~ ('^' || v_code || '[0-9]{9}$') then raise exception '編號格式不對'; end if;
  if c.contract_no is not null then
    if c.contract_no = p_no then return; end if;
    raise exception '已經有編號，不能更改';
  end if;
  update public.contracts set contract_no = p_no, archive_no = p_archive, updated_at = now() where id = p_id;
end $$;

-- ── 我現在要處理的（畫面顯示用）：sign／stamp／archive ──
create or replace function public.contract_todo() returns table (contract_id bigint, task text, seal_id bigint)
language sql stable security definer set search_path = public as $$
  select c.id, 'sign', null::bigint from public.contracts c
   where c.status in ('簽核中','律師審閱中') and public.has_duty(c.step, c.dept_id)
  union all
  select c.id, 'stamp', s from public.contracts c, unnest(c.seal_ids) s
   where c.status = '待用印' and public.has_duty('seal_keeper', null, s)
     and not exists (select 1 from public.contract_steps x where x.contract_id = c.id and x.round = c.round and x.action = '用印' and x.seal_id = s)
  union all
  select c.id, 'archive', null from public.contracts c where c.status = '待歸檔' and public.has_duty('contract_admin')
$$;
-- 簽核紀錄要顯示姓名，但一般人讀不到 users，所以只回傳看得到的合約牽涉到的人名
create or replace function public.contract_people() returns table (id bigint, name text)
language sql stable security definer set search_path = public as $$
  with v as (select c.id, c.applicant_id from public.contracts c where public.contract_visible(c.id)),
  p as (select applicant_id as uid from v
        union select s.actor_id from public.contract_steps s join v on v.id = s.contract_id
        union select s.behalf_id from public.contract_steps s join v on v.id = s.contract_id)
  select u.id, u.name from public.users u join p on p.uid = u.id
$$;

-- ── 權限 ──
alter table public.contracts      enable row level security;
alter table public.contract_steps enable row level security;
revoke all on table public.contracts, public.contract_steps from public, anon, authenticated;
grant select on table public.contracts, public.contract_steps to authenticated;
drop policy if exists contracts_select on public.contracts;
create policy contracts_select on public.contracts for select to authenticated using (public.contract_visible(id));
drop policy if exists contract_steps_select on public.contract_steps;
create policy contract_steps_select on public.contract_steps for select to authenticated using (public.contract_visible(contract_id));

do $$ declare f text; t text; begin
  -- 先全部收回，再只開放前端要用的
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_has_holder','contract_behalf','contract_key','contract_lock','contract_log','contract_visible','contract_save',
      'contract_submit','contract_act','contract_stamp','contract_finish','contract_assign_no','contract_todo','contract_people') loop
    execute format('revoke all on function %s from public, anon, authenticated', f);
  end loop;
  for f in select oid::regprocedure::text from pg_proc where pronamespace = 'public'::regnamespace
    and proname in ('contract_visible','contract_save','contract_submit','contract_act','contract_stamp','contract_finish','contract_todo','contract_people') loop
    execute format('grant execute on function %s to authenticated', f);
  end loop;
  grant execute on function public.contract_assign_no(bigint, text, text) to service_role;
  foreach t in array array['contracts','contract_steps'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

commit;
