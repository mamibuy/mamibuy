-- 合約部門可自選（2026-12-01）
-- 一句話：個人設定的部門只當預設值，申請時每個人都能改選；送出過就不能再換。
-- 只重寫 contract_save 一支函式，資料、表、權限都不動；接在 20261201000000 之後，可重複執行。
-- 要先執行這支，再上新的網站（舊網站照樣能用）。
begin;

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
    file_sha256 = nullif(p->>'file_sha256',''), marks = coalesce(p->'marks','[]'),
    rev = rev + 1, updated_at = now()
  where id = c.id;
  return c.id;
end $$;

revoke all on function public.contract_save(bigint, int, jsonb) from public, anon, authenticated;
grant execute on function public.contract_save(bigint, int, jsonb) to authenticated;

commit;
