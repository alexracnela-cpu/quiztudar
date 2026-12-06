-- QuizTudar: tabelas do ranking ao vivo e dos links curtos.
-- Cole tudo no Supabase (SQL Editor → New query) e clique em Run. Pode rodar mais de uma vez.

create table if not exists public.quizzes (
  id         text primary key check (id ~ '^[A-Za-z0-9_-]{6,40}$'),
  data       jsonb not null check (pg_column_size(data) < 500000),
  created_at timestamptz not null default now()
);

create table if not exists public.scores (
  id         bigint generated always as identity primary key,
  quiz_id    text not null check (quiz_id ~ '^[A-Za-z0-9_-]{6,40}$'),
  name       text not null check (char_length(name) between 1 and 24),
  points     int  not null check (points between 0 and 50000),
  correct    int  not null check (correct between 0 and 50),
  created_at timestamptz not null default now()
);

create index if not exists scores_quiz_idx on public.scores (quiz_id, points desc);

-- Segurança: qualquer pessoa com o link pode ler e adicionar,
-- mas ninguém pode alterar nem apagar quizzes ou pontuações.
alter table public.quizzes enable row level security;
alter table public.scores  enable row level security;

drop policy if exists "ler quizzes"      on public.quizzes;
drop policy if exists "criar quizzes"    on public.quizzes;
drop policy if exists "ler placar"       on public.scores;
drop policy if exists "registrar pontos" on public.scores;

create policy "ler quizzes"      on public.quizzes for select to anon, authenticated using (true);
create policy "criar quizzes"    on public.quizzes for insert to anon, authenticated with check (true);
create policy "ler placar"       on public.scores  for select to anon, authenticated using (true);
create policy "registrar pontos" on public.scores  for insert to anon, authenticated with check (true);

grant select, insert on public.quizzes to anon, authenticated;
grant select, insert on public.scores  to anon, authenticated;
