-- 電子用印：申請人也能上傳雙方用印的檔案歸檔（2026-12-21）
-- 一句話：電子用印原本只有管理部能歸檔；現在申請人也可以，上傳後存進 NAS、合約直接變「已簽收」。
-- - 對方還沒回傳時（甲、丙），申請人或管理部可以直接上傳雙方用印的檔案：會記「廠商已用印」，對方的連結自動作廢。
-- - 管理部原本能做的都不變；紙本流程不變（還是要交紙本給行政填鐵櫃位置）。
-- 只換兩個函式，不動資料表和資料。接在 20261219000000 之後，可重複執行。
begin;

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
    -- 申請人或管理部。還在等對方時也可以直接上傳雙方用印的檔案：上傳就代表對方已用印，對方的連結會自動作廢
    if not (c.status = '待歸檔' or (c.status = '待廠商用印' and (c.seal_mode = '紙本' or coalesce(c.party->>'mode', '') in ('甲','丙')))) then raise exception '這份合約現在不能歸檔'; end if;
    if not (adm or me) then raise exception '只有申請人或管理部可以歸檔'; end if;
    if coalesce(btrim(p_text), '') = '' then raise exception '請填歸檔位置'; end if;
    if me then bh := null; end if;
    if c.status = '待廠商用印' then
      perform public.contract_log(c, case when me then 'applicant' else 'contract_admin' end, '廠商已用印', null, bh, '{}', case when c.seal_mode = '紙本' then '上傳收回的合約' else '上傳雙方用印的檔案' end);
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
  perform public.contract_log(c, case when p_action = '紙本歸檔' then 'contract_admin' when me then 'applicant' else 'contract_admin' end, p_action, null, bh, '{}', p_text);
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
  -- 待歸檔：申請人都看得到；電子的管理部也看得到（誰先做都可以）。紙本等廠商用印時申請人就能上傳
  select c.id, 'archive', null from public.contracts c
   where (c.applicant_id = public.app_user_id() and (c.status = '待歸檔' or (c.seal_mode = '紙本' and c.status = '待廠商用印')))
      or (c.seal_mode <> '紙本' and c.status = '待歸檔' and public.has_duty('contract_admin'))
  union all
  -- 紙本：行政收紙本、填鐵櫃位置
  select c.id, 'paper', null from public.contracts c where c.status = '待紙本歸檔' and public.has_duty('contract_admin')
$$;
revoke all on function public.contract_todo() from public, anon;
grant execute on function public.contract_todo() to authenticated;

commit;
