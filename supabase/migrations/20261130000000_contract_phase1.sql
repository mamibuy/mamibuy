-- 2026-11-30 合約用印 第 1 期：公司、部門、印章、職務、代理人
-- 一句話：只新增資料表與一支判斷函式，不修改既有的表、政策、資料。可以重複執行。
-- 前置：20261127000000_tighten_project_permissions.sql（用到 app_role、app_user_id、audit_trigger）
--
-- 權限：
--   companies / departments / seals      登入者可讀；只有 admin 能改指定欄位，不能新增刪除
--   user_departments / user_duties / duty_delegates   admin 讀寫；其他人只看得到跟自己有關的
--   印章「原圖」不放在資料庫，之後放 Mac mini（這裡只有尺寸）

begin;

-- ── 1. 公司（短名對應 projects.company、users.company，不開放改短名）──
create table if not exists public.companies (
  id           bigint generated always as identity primary key,
  short_name   text not null unique,
  full_name    text,
  tax_id       text check (tax_id is null or tax_id ~ '^[0-9]{8}$'),
  seal_enabled boolean not null default false,
  sort         int not null default 0
);
insert into public.companies (short_name, seal_enabled, sort) values
  ('紳太', true, 1), ('匯太', false, 2), ('和和研', true, 3)
on conflict (short_name) do nothing;

-- ── 2. 部門（code＝合約編號開頭；sheet_tab＝NEW合約編號表的分頁，空的代表還沒確認）──
create table if not exists public.departments (
  id        bigint generated always as identity primary key,
  code      text not null unique check (code ~ '^[A-Z]{2,4}$'),
  name      text not null check (btrim(name) <> ''),
  sheet_tab text,
  active    boolean not null default true,
  sort      int not null default 0
);
insert into public.departments (code, name, sheet_tab, sort) values
  ('PN', '社群', 'PN合約', 1), ('EG', '開團（團購）', 'EG開團(廠商/KOL)', 2),
  ('MK', '廣告部', 'MK(業務部)', 3), ('HR', '管理部', null, 4), ('BD', '和和研', 'BD(和和研)', 5)
on conflict (code) do nothing;

-- ── 3. 印章（尺寸單位 mm，上線前由 admin 填）──
create table if not exists public.seals (
  id         bigint generated always as identity primary key,
  company_id bigint not null references public.companies(id) on delete restrict,
  kind       text not null check (kind in ('大章','小章')),
  width_mm   numeric(5,1) check (width_mm  > 0 and width_mm  <= 150),
  height_mm  numeric(5,1) check (height_mm > 0 and height_mm <= 150),
  active     boolean not null default true,
  unique (company_id, kind),
  check ((width_mm is null) = (height_mm is null))
);
insert into public.seals (company_id, kind)
  select c.id, k.kind from public.companies c cross join (values ('大章'), ('小章')) k(kind)
   where c.seal_enabled
on conflict (company_id, kind) do nothing;

-- ── 4. 每個帳號的部門（不放在 users，admin-users Edge Function 不用改）──
create table if not exists public.user_departments (
  id      bigint generated always as identity primary key,
  user_id bigint not null unique references public.users(id) on delete restrict,
  dept_id bigint not null references public.departments(id) on delete restrict
);

-- ── 5. 職務：dept_head 要指定部門、seal_keeper 要指定印章，其餘不能帶範圍 ──
create table if not exists public.user_duties (
  id      bigint generated always as identity primary key,
  user_id bigint not null references public.users(id) on delete restrict,
  duty    text not null check (duty in ('contract_clerk','dept_head','contract_finance','contract_admin','chairman','seal_keeper')),
  dept_id bigint references public.departments(id) on delete restrict,
  seal_id bigint references public.seals(id) on delete restrict,
  check ((duty = 'dept_head') = (dept_id is not null)),
  check ((duty = 'seal_keeper') = (seal_id is not null))
);
create unique index if not exists user_duties_once on public.user_duties (user_id, duty, coalesce(dept_id,0), coalesce(seal_id,0));
-- 一顆章只有一位保管人
create unique index if not exists user_duties_one_keeper on public.user_duties (seal_id) where seal_id is not null;

-- ── 6. 代理人：綁在某一筆職務上，起訖日含當天（台灣時間）；代理不能再代理 ──
create table if not exists public.duty_delegates (
  id          bigint generated always as identity primary key,
  duty_id     bigint not null references public.user_duties(id) on delete cascade,
  delegate_id bigint not null references public.users(id) on delete restrict,
  starts_on   date not null,
  ends_on     date not null,
  check (ends_on >= starts_on)
);
create index if not exists duty_delegates_duty_idx on public.duty_delegates(duty_id);

create or replace function public.duty_delegates_guard() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if exists (select 1 from public.user_duties d where d.id = new.duty_id and d.user_id = new.delegate_id) then
    raise exception '代理人不能是本人';
  end if;
  return new;
end $$;
revoke all on function public.duty_delegates_guard() from public, anon, authenticated;
drop trigger if exists duty_delegates_guard on public.duty_delegates;
create trigger duty_delegates_guard before insert or update on public.duty_delegates
  for each row execute function public.duty_delegates_guard();

-- ── 7. 目前登入者有沒有某個職務（含今天有效的代理）──
-- 一定回傳 true／false，不會是 NULL。範圍沒給就不會對到 dept_head／seal_keeper。
-- 職務本人被停用，代理也一起失效。
create or replace function public.has_duty(p_duty text, p_dept bigint default null, p_seal bigint default null) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (
    select 1
      from public.user_duties d
      join public.users u on u.id = d.user_id and u.active is true
     where d.duty = p_duty
       and (d.dept_id is null or d.dept_id = p_dept)
       and (d.seal_id is null or d.seal_id = p_seal)
       and (d.user_id = public.app_user_id()
            or exists (select 1 from public.duty_delegates g
                        where g.duty_id = d.id and g.delegate_id = public.app_user_id()
                          and (now() at time zone 'Asia/Taipei')::date between g.starts_on and g.ends_on))
  )
$$;
revoke all on function public.has_duty(text, bigint, bigint) from public, anon;
grant execute on function public.has_duty(text, bigint, bigint) to authenticated;

-- 我擁有的職務（RLS 用；security definer 避免兩張表的政策互相遞迴）
create or replace function public.is_my_duty(p_duty_id bigint) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.user_duties d where d.id = p_duty_id and d.user_id = public.app_user_id())
$$;
revoke all on function public.is_my_duty(bigint) from public, anon;
grant execute on function public.is_my_duty(bigint) to authenticated;
create or replace function public.is_my_delegated_duty(p_duty_id bigint) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.duty_delegates g where g.duty_id = p_duty_id and g.delegate_id = public.app_user_id())
$$;
revoke all on function public.is_my_delegated_duty(bigint) from public, anon;
grant execute on function public.is_my_delegated_duty(bigint) to authenticated;

-- ── 8. 權限 ──
alter table public.companies        enable row level security;
alter table public.departments      enable row level security;
alter table public.seals            enable row level security;
alter table public.user_departments enable row level security;
alter table public.user_duties      enable row level security;
alter table public.duty_delegates   enable row level security;
revoke all on table public.companies, public.departments, public.seals,
  public.user_departments, public.user_duties, public.duty_delegates from public, anon, authenticated;

grant select on table public.companies, public.departments, public.seals to authenticated;
grant update (full_name, tax_id)              on table public.companies   to authenticated;
grant update (name, sheet_tab, active)        on table public.departments to authenticated;
grant update (width_mm, height_mm, active)    on table public.seals       to authenticated;
grant select, insert, update, delete on table public.user_departments to authenticated;
grant select, insert, delete on table public.user_duties, public.duty_delegates to authenticated;

do $$ declare t text; begin
  foreach t in array array['companies','departments','seals'] loop
    execute format('drop policy if exists %I on public.%I', t||'_select', t);
    execute format('create policy %I on public.%I for select to authenticated using ((select public.app_role()) is not null)', t||'_select', t);
    execute format('drop policy if exists %I on public.%I', t||'_update', t);
    execute format('create policy %I on public.%I for update to authenticated using ((select public.app_role()) = ''admin'') with check ((select public.app_role()) = ''admin'')', t||'_update', t);
  end loop;
  foreach t in array array['user_departments','user_duties','duty_delegates'] loop
    execute format('drop policy if exists %I on public.%I', t||'_admin', t);
    execute format('create policy %I on public.%I for all to authenticated using ((select public.app_role()) = ''admin'') with check ((select public.app_role()) = ''admin'')', t||'_admin', t);
  end loop;
  foreach t in array array['companies','departments','seals','user_departments','user_duties','duty_delegates'] loop
    execute format('drop trigger if exists %I on public.%I', 'audit_'||t, t);
    execute format('create trigger %I after insert or update or delete on public.%I for each row execute function public.audit_trigger()', 'audit_'||t, t);
  end loop;
end $$;

drop policy if exists user_departments_mine on public.user_departments;
create policy user_departments_mine on public.user_departments for select to authenticated
  using (user_id = (select public.app_user_id()));
drop policy if exists user_duties_mine on public.user_duties;
create policy user_duties_mine on public.user_duties for select to authenticated
  using (user_id = (select public.app_user_id()) or public.is_my_delegated_duty(id));
drop policy if exists duty_delegates_mine on public.duty_delegates;
create policy duty_delegates_mine on public.duty_delegates for select to authenticated
  using (delegate_id = (select public.app_user_id()) or public.is_my_duty(duty_id));

commit;
