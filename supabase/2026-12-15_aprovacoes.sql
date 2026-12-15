-- ════════════════════════════════════════════════════════════════════════
-- 15/12/2026: aprovacao do gestor feita NO PAINEL (solucao temporaria)
-- Cole tudo no SQL Editor do Supabase e clique em Run. Pode rodar de novo sem problema.
--
-- Por que existe: no mapeia o gestor so aprova quem esta no mesmo setor dele; um gestor que
-- cuida de varios setores fica travado. No painel ele aprova/reprova e a decisao fica gravada
-- AQUI (o mapeia continua "Aguardando gestor" ate alguem lancar la; a lista sai no Admin).
--
--  * acessos.pode_aprovar: o admin liga por usuario e empresa (botao "Aprova" no Admin)
--  * atividades_ref: setor/cargo/funcionario de cada atividade (o robo grava a cada rodada)
--  * decisoes_painel: uma decisao por atividade (aprovada/reprovada, motivo, quem, quando)
--  * so decide quem tem pode_aprovar na empresa E ve aquela pessoa (filtro do botao 👁)
-- ════════════════════════════════════════════════════════════════════════

alter table public.acessos add column if not exists pode_aprovar boolean not null default false;

create table if not exists public.atividades_ref (
  id            text primary key,
  empresa       text not null references public.empresas(slug) on delete cascade on update cascade,
  setor         text not null default '',
  cargo         text not null default '',
  funcionario   text not null default '',
  atividade     text not null default '',
  atualizado_em timestamptz not null default now()
);
create index if not exists atividades_ref_empresa on public.atividades_ref (empresa);

create table if not exists public.decisoes_painel (
  atividade_id  text primary key,
  empresa       text not null references public.empresas(slug) on delete cascade on update cascade,
  decisao       text not null check (decisao in ('aprovada', 'reprovada')),
  motivo        text not null default '',
  usuario       uuid references public.perfis(id) on delete set null,
  usuario_nome  text not null default '',
  decidido_em   timestamptz not null default now(),
  check (decisao = 'aprovada' or length(trim(motivo)) > 0)
);
create index if not exists decisoes_painel_empresa on public.decisoes_painel (empresa);

-- mesma comparacao do robo: sem acento, sem maiuscula, so letras e numeros
create extension if not exists unaccent with schema extensions;
create or replace function public._chave(s text) returns text
language sql immutable set search_path = public, extensions as $$
  select regexp_replace(lower(extensions.unaccent(coalesce(s, ''))), '[^a-z0-9]', '', 'g');
$$;

-- a pessoa logada ve esta atividade? (acesso a empresa + filtro do botao 👁)
create or replace function public.pode_ver_atividade(p_id text) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from perfis where id = auth.uid() and ativo)
     and exists (
       select 1 from atividades_ref r
        where r.id = p_id
          and public.pode_ver(r.empresa)
          and (public.eh_admin()
               or not exists (select 1 from filtros f where f.usuario = auth.uid() and f.empresa = r.empresa)
               or exists (select 1 from filtros f
                           where f.usuario = auth.uid() and f.empresa = r.empresa
                             and (public._chave(r.setor)       in (select public._chave(x) from unnest(f.setores) x)
                               or public._chave(r.cargo)       in (select public._chave(x) from unnest(f.cargos) x)
                               or public._chave(r.funcionario) in (select public._chave(x) from unnest(f.funcionarios) x)))));
$$;

-- ... e pode decidir? (ve a atividade + tem "Aprova" ligado naquela empresa, ou e admin)
create or replace function public.pode_decidir(p_id text) returns boolean
language sql stable security definer set search_path = public as $$
  select public.pode_ver_atividade(p_id)
     and (public.eh_admin()
          or exists (select 1 from atividades_ref r join acessos a on a.empresa = r.empresa
                      where r.id = p_id and a.usuario = auth.uid() and a.pode_aprovar));
$$;

revoke all on function public.pode_ver_atividade(text) from public, anon;
revoke all on function public.pode_decidir(text) from public, anon;
grant execute on function public.pode_ver_atividade(text) to authenticated;
grant execute on function public.pode_decidir(text) to authenticated;

-- quem decidiu e quando: sempre o usuario logado e a hora do banco (ninguem consegue forjar)
create or replace function public._decisao_carimbo() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  new.usuario := auth.uid();
  new.usuario_nome := coalesce((select nome from perfis where id = auth.uid()), '');
  new.decidido_em := now();
  new.empresa := (select empresa from atividades_ref where id = new.atividade_id);
  return new;
end $$;
drop trigger if exists decisao_carimbo on public.decisoes_painel;
create trigger decisao_carimbo before insert or update on public.decisoes_painel
  for each row execute function public._decisao_carimbo();

alter table public.atividades_ref  enable row level security;
alter table public.decisoes_painel enable row level security;
revoke all on public.atividades_ref, public.decisoes_painel from anon;
revoke all on public.atividades_ref from authenticated;
grant select on public.atividades_ref to authenticated;   -- so o admin le (regra abaixo): lista para lancar no mapeia
grant select, insert, update, delete on public.decisoes_painel to authenticated;
grant select, insert, update, delete on public.atividades_ref, public.decisoes_painel to service_role;

drop policy if exists atividades_ref_admin on public.atividades_ref;
create policy atividades_ref_admin on public.atividades_ref for select to authenticated using (public.eh_admin());

drop policy if exists decisoes_ver    on public.decisoes_painel;
drop policy if exists decisoes_criar  on public.decisoes_painel;
drop policy if exists decisoes_mudar  on public.decisoes_painel;
drop policy if exists decisoes_apagar on public.decisoes_painel;
create policy decisoes_ver    on public.decisoes_painel for select to authenticated using (public.eh_admin() or public.pode_ver_atividade(atividade_id));
create policy decisoes_criar  on public.decisoes_painel for insert to authenticated with check (public.pode_decidir(atividade_id));
create policy decisoes_mudar  on public.decisoes_painel for update to authenticated using (public.pode_decidir(atividade_id)) with check (public.pode_decidir(atividade_id));
create policy decisoes_apagar on public.decisoes_painel for delete to authenticated using (public.pode_decidir(atividade_id));
