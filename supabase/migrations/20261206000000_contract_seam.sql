-- 合約騎縫章（2026-12-01）
-- 一句話：合約多一個「騎縫章」欄位（用哪顆大章、高度在哪），送出時檢查；改騎縫要從部門主管重新簽。
-- 加一個欄位（預設空的，原有資料不變）、一支檢查函式與觸發器，重寫 contract_save 和 contract_key。接在 20261204000000 之後，可重複執行。
-- 要先執行這支，再上新的網站（舊網站照樣能用，沒帶騎縫就維持原樣）。
-- 格式：[{"seal_id": 大章, "y_mm": 印章中心離頁面上緣}]，一律貼右緣、全部頁數。
begin;

alter table public.contracts add column if not exists seams jsonb not null default '[]';
do $$ begin
  if not exists (select 1 from pg_constraint where conname = 'contracts_seams_array' and conrelid = 'public.contracts'::regclass) then
    alter table public.contracts add constraint contracts_seams_array check (jsonb_typeof(seams) = 'array');
  end if;
end $$;

create or replace function public.contract_key(c public.contracts) returns jsonb
language sql stable set search_path = public as $$
  select jsonb_build_object('company', c.company_ids, 'seal', c.seal_ids, 'kind', c.kind, 'mode', c.seal_mode,
    'vendor', c.vendor_signed, 'who', c.counterparty, 'from', c.starts_on, 'to', c.ends_on, 'copies', c.copies,
    'file', c.file_sha256, 'marks', c.marks)
    || case when c.seams = '[]'::jsonb then '{}'::jsonb else jsonb_build_object('seams', c.seams) end   -- 沒有騎縫的跟以前一樣，已退回的合約不會被迫重簽
$$;
revoke all on function public.contract_key(public.contracts) from public, anon, authenticated;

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
    file_sha256 = nullif(p->>'file_sha256',''), marks = coalesce(p->'marks','[]'), seams = coalesce(p->'seams', c.seams),
    rev = rev + 1, updated_at = now()
  where id = c.id;
  return c.id;
end $$;

revoke all on function public.contract_save(bigint, int, jsonb) from public, anon, authenticated;
grant execute on function public.contract_save(bigint, int, jsonb) to authenticated;

-- 送出／重送時檢查騎縫章（排在 contract_file_guard 之後，檔案一定已登記）
create or replace function public.contract_seam_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare pg jsonb; m jsonb; s public.seals; low numeric; y numeric;
begin
  if not (old.status in ('草稿','退回') and new.status in ('簽核中','待用印')) or new.seams = '[]'::jsonb then return new; end if;
  select pages into pg from public.contract_files where sha256 = new.file_sha256 and uploader_id = new.applicant_id;
  if pg is null then raise exception '合約檔還沒上傳完成，請重新選檔'; end if;
  if jsonb_array_length(pg) < 2 then raise exception '只有一頁的合約不能蓋騎縫章'; end if;
  if jsonb_array_length(new.seams) > 10 then raise exception '騎縫章太多'; end if;
  select min((x->>'h')::numeric) into low from jsonb_array_elements(pg) x;
  for m in select * from jsonb_array_elements(new.seams) loop
    if jsonb_typeof(m) is distinct from 'object' or jsonb_typeof(m->'seal_id') is distinct from 'number' or jsonb_typeof(m->'y_mm') is distinct from 'number' then raise exception '騎縫章格式不對'; end if;
    if (m->>'seal_id') !~ '^[0-9]{1,15}$' then raise exception '騎縫章格式不對'; end if;
    select * into s from public.seals where id = (m->>'seal_id')::bigint;
    if s.id is null or not coalesce(s.id = any(new.seal_ids), false) then raise exception '騎縫章用到沒有申請的印章'; end if;
    if s.kind <> '大章' then raise exception '騎縫章只能用大章'; end if;
    if s.height_mm is null then raise exception '大章還沒設定尺寸，不能蓋騎縫章'; end if;
    y := (m->>'y_mm')::numeric;
    if not coalesce(y - s.height_mm / 2 >= 0 and y + s.height_mm / 2 <= low, false) then raise exception '騎縫章超出頁面'; end if;
  end loop;
  if exists (select 1 from jsonb_array_elements(new.seams) with ordinality a(v, i) join jsonb_array_elements(new.seams) with ordinality b(v, i) on a.i < b.i
              join public.seals p on p.id = (a.v->>'seal_id')::bigint join public.seals q on q.id = (b.v->>'seal_id')::bigint
             where p.id = q.id or abs((a.v->>'y_mm')::numeric - (b.v->>'y_mm')::numeric) < (p.height_mm + q.height_mm) / 2) then
    raise exception '騎縫章重疊，請上下錯開'; end if;
  return new;
end $$;
revoke all on function public.contract_seam_guard() from public, anon, authenticated;
drop trigger if exists contract_seam_guard on public.contracts;
create trigger contract_seam_guard before update on public.contracts for each row execute function public.contract_seam_guard();

commit;
