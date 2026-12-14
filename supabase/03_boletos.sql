-- Vívora — tabela dos boletos emitidos no Inter pelo Vívora.
-- Pode rodar a qualquer momento; não mexe em nada que já existe.
--
-- A chave única (pedido, parcela) é a trava contra emissão em duplicidade: o Vívora grava a
-- linha ANTES de chamar o Inter, então duas emissões do mesmo pedido nunca passam juntas.

create table if not exists public.vivo_boletos (
  id            bigint generated always as identity primary key,
  pedido        bigint   not null,                -- nº do pedido no Aton
  parcela       smallint not null,                -- 1, 2, ...
  parcelas      smallint not null,                -- total de parcelas do pedido
  condicao      text     not null,                -- ex.: "28/35 Dias"
  nota          text     not null,                -- nº da nota fiscal
  serie         text,
  emissao_nota  date     not null,
  seu_numero    text     not null,                -- o que vai no boleto: nota, ou nota.01, nota.02...
  pagador_nome  text,
  pagador_doc   text,
  valor         numeric(12,2) not null check (valor > 0),
  vencimento    date     not null,
  status        text     not null default 'emitindo'
                check (status in ('emitindo', 'emitido', 'erro', 'cancelado')),
  inter_codigo  text,                             -- codigoSolicitacao do Inter
  erro          text,
  criado_por    uuid     default auth.uid(),
  criado_em     timestamptz not null default now(),
  atualizado_em timestamptz not null default now(),
  unique (pedido, parcela)
);

create index if not exists vivo_boletos_nota on public.vivo_boletos (nota);

alter table public.vivo_boletos enable row level security;
revoke all on public.vivo_boletos from anon, authenticated;
grant select, insert, update on public.vivo_boletos to authenticated;  -- sem delete

drop policy if exists "vivo_boletos: autorizados leem" on public.vivo_boletos;
create policy "vivo_boletos: autorizados leem" on public.vivo_boletos
  for select to authenticated
  using (exists (select 1 from public.vivo_usuarios u where u.user_id = (select auth.uid())));

drop policy if exists "vivo_boletos: autorizados inserem" on public.vivo_boletos;
create policy "vivo_boletos: autorizados inserem" on public.vivo_boletos
  for insert to authenticated
  with check (exists (select 1 from public.vivo_usuarios u where u.user_id = (select auth.uid())));

drop policy if exists "vivo_boletos: autorizados alteram" on public.vivo_boletos;
create policy "vivo_boletos: autorizados alteram" on public.vivo_boletos
  for update to authenticated
  using (exists (select 1 from public.vivo_usuarios u where u.user_id = (select auth.uid())))
  with check (exists (select 1 from public.vivo_usuarios u where u.user_id = (select auth.uid())));

-- Confira: deve aparecer vivo_boletos com rowsecurity = true.
select tablename, rowsecurity from pg_tables where schemaname = 'public' order by tablename;
