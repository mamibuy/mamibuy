-- 合約用印：新增「發票章」（統一發票專用章）（2026-12-10）
-- 一句話：印章種類多一種「發票章」，紳太、和和研各一顆（尺寸照 12/09 掃描實量），保管人照大小章一樣是阿寧。
-- 申請表會自動多出「發票章」可勾；騎縫章仍然只能用大章；登記表的大章／小章欄不變。

alter table public.seals drop constraint if exists seals_kind_check;
alter table public.seals add constraint seals_kind_check check (kind in ('大章','小章','發票章'));

insert into public.seals (company_id, kind, width_mm, height_mm)
select c.id, '發票章', x.w, x.h
from (values ('紳太', 39.8, 34.8), ('和和研', 39.4, 35.2)) x(co, w, h)
join public.companies c on c.short_name = x.co
on conflict (company_id, kind) do nothing;

-- 保管人：跟同公司大章同一位
insert into public.user_duties (user_id, duty, seal_id)
select k.user_id, 'seal_keeper', s.id
from public.seals s
join public.seals big on big.company_id = s.company_id and big.kind = '大章'
join public.user_duties k on k.duty = 'seal_keeper' and k.seal_id = big.id
where s.kind = '發票章'
  and not exists (select 1 from public.user_duties d where d.seal_id = s.id);
