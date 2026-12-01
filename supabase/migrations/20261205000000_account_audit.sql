-- 帳號管理補操作人（2026-12-01）
-- 一句話：帳號的新增、修改、改密碼、寄重設信都記下是誰做的；換 Email 或改密碼會讓舊裝置登出。
-- 要先執行這支，再部署 Edge Function admin-users（舊的 Edge Function 照樣能用，只是沒有操作人）。
-- 只改寫 audit_trigger（其他表的紀錄方式不變）、新增兩支只有 service role 能用的函式。可重複執行。
begin;

create or replace function public.audit_trigger() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  o jsonb := case when tg_op <> 'INSERT' then to_jsonb(old) end;
  n jsonb := case when tg_op <> 'DELETE' then to_jsonb(new) end;
  diff jsonb;
  -- 一般操作看登入者；帳號管理（service role）看 admin_user_write 交代的操作人
  who uuid := coalesce(auth.uid(), nullif(current_setting('app.audit_actor', true), '')::uuid);
begin
  -- 保險：就算哪天 users 又有 password 欄位，也不寫進紀錄
  o := o - 'password';
  n := n - 'password';
  if tg_op = 'UPDATE' then
    select jsonb_object_agg(k, jsonb_build_array(o -> k, n -> k)) into diff
      from jsonb_object_keys(n) k
     where (o -> k) is distinct from (n -> k);
    if diff is null then return new; end if;   -- 沒有實際變動就不記
  else
    diff := coalesce(n, o);
  end if;
  insert into public.audit_log (table_name, row_id, action, actor_auth, actor_name, changes)
  values (tg_table_name, coalesce(n, o) ->> 'id', tg_op, who,
          (select name from public.users where auth_id = who limit 1), diff);
  return coalesce(new, old);
end $$;
revoke all on function public.audit_trigger() from public, anon, authenticated;

-- 新增或修改帳號；p_id 空的＝新增。操作人必須是啟用中的管理員，函式自己再查一次
create or replace function public.admin_user_write(p_actor uuid, p_id bigint, p jsonb) returns jsonb
language plpgsql security definer set search_path = public as $$
declare r public.users; k text;
begin
  if not exists (select 1 from public.users where auth_id = p_actor and active and role = 'admin') then raise exception '只有管理員可以管理帳號'; end if;
  for k in select jsonb_object_keys(p) loop
    if k not in ('name','email','role','company','active','auth_id') then raise exception '不支援的欄位 %', k; end if;
  end loop;
  perform set_config('app.audit_actor', p_actor::text, true);
  if p_id is null then
    insert into public.users (name, email, role, company, active, auth_id)
    values (p->>'name', p->>'email', p->>'role', p->>'company', coalesce((p->>'active')::boolean, true), (p->>'auth_id')::uuid) returning * into r;
  else
    update public.users u set
      name    = case when p ? 'name'    then p->>'name'    else u.name end,
      email   = case when p ? 'email'   then p->>'email'   else u.email end,
      role    = case when p ? 'role'    then p->>'role'    else u.role end,
      company = case when p ? 'company' then p->>'company' else u.company end,
      active  = case when p ? 'active'  then (p->>'active')::boolean else u.active end,
      auth_id = case when p ? 'auth_id' then (p->>'auth_id')::uuid   else u.auth_id end
    where u.id = p_id returning * into r;
    if r.id is null then raise exception '找不到此帳號'; end if;
  end if;
  perform set_config('app.audit_actor', '', true);
  return jsonb_build_object('id', r.id, 'auth_id', r.auth_id, 'name', r.name, 'email', r.email, 'role', r.role, 'company', r.company, 'active', r.active);
end $$;

-- 不會動到 users 的動作（改密碼、寄重設信）也記一筆；p_signout＝登出所有裝置。紀錄不含密碼
create or replace function public.admin_user_event(p_actor uuid, p_id bigint, p_event text, p_signout boolean) returns void
language plpgsql security definer set search_path = public as $$
declare n text; a uuid;
begin
  select name into n from public.users where auth_id = p_actor and active and role = 'admin';
  if not found then raise exception '只有管理員可以管理帳號'; end if;
  if p_event not in ('設定密碼','寄重設信','寄邀請信','換Email後登出') then raise exception '不支援的動作'; end if;
  select auth_id into a from public.users where id = p_id;
  if not found then raise exception '找不到此帳號'; end if;
  if p_signout and a is not null then delete from auth.sessions where user_id = a; end if;
  insert into public.audit_log (table_name, row_id, action, actor_auth, actor_name, changes)
  values ('users', p_id::text, 'EVENT', p_actor, n, jsonb_build_object('event', p_event, 'signout', p_signout));
end $$;

revoke all on function public.admin_user_write(uuid, bigint, jsonb), public.admin_user_event(uuid, bigint, text, boolean) from public, anon, authenticated;
grant execute on function public.admin_user_write(uuid, bigint, jsonb), public.admin_user_event(uuid, bigint, text, boolean) to service_role;

commit;
