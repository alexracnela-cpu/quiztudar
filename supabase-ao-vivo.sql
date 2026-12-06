-- QuizTudar: salas ao vivo e power-ups.
-- Rode DEPOIS do supabase.sql. Cole tudo no Supabase (SQL Editor → New query) e clique em Run.
-- Pode rodar mais de uma vez.

-- Com power-ups e sequências, a pontuação máxima por quiz aumenta.
alter table public.scores drop constraint if exists scores_points_check;
alter table public.scores add constraint scores_points_check check (points between 0 and 200000);

create table if not exists public.rooms (
  code        text primary key,
  quiz_id     text not null,
  host_secret text not null,
  status      text not null default 'lobby' check (status in ('lobby', 'playing', 'ended')),
  created_at  timestamptz not null default now(),
  started_at  timestamptz
);

create table if not exists public.room_players (
  id        bigint generated always as identity primary key,
  room_code text not null references public.rooms(code) on delete cascade,
  name      text not null check (char_length(name) between 1 and 24),
  secret    text not null,
  points    int  not null default 0 check (points between 0 and 200000),
  correct   int  not null default 0 check (correct between 0 and 50),
  answered  int  not null default 0 check (answered between 0 and 50),
  finished  boolean not null default false,
  kicked    boolean not null default false,
  joined_at timestamptz not null default now(),
  unique (room_code, name)
);

-- As tabelas ficam fechadas: o site só acessa as salas pelas funções abaixo,
-- que conferem o "segredo" do anfitrião e de cada jogador.
alter table public.rooms        enable row level security;
alter table public.room_players enable row level security;
revoke all on public.rooms, public.room_players from anon, authenticated;

create or replace function public.create_room(p_quiz_id text, p_secret text)
returns text language plpgsql security definer set search_path = public as $$
declare v_code text;
begin
  if not exists (select 1 from quizzes where id = p_quiz_id) then raise exception 'Quiz não encontrado.'; end if;
  if char_length(p_secret) < 20 then raise exception 'Segredo inválido.'; end if;
  delete from rooms where created_at < now() - interval '2 days'; -- limpa salas antigas
  loop
    v_code := lpad(floor(random() * 1000000)::int::text, 6, '0');
    exit when not exists (select 1 from rooms where code = v_code);
  end loop;
  insert into rooms (code, quiz_id, host_secret) values (v_code, p_quiz_id, p_secret);
  return v_code;
end $$;

create or replace function public.join_room(p_code text, p_name text, p_secret text)
returns json language plpgsql security definer set search_path = public as $$
declare r rooms; v_id bigint;
begin
  select * into r from rooms where code = p_code;
  if not found then raise exception 'Sala não encontrada. Confira o código.'; end if;
  if r.status = 'ended' then raise exception 'Este jogo já terminou.'; end if;
  if char_length(p_secret) < 20 then raise exception 'Segredo inválido.'; end if;
  select id into v_id from room_players
    where room_code = p_code and name = p_name and secret = p_secret and not kicked;
  if v_id is null then
    if exists (select 1 from room_players where room_code = p_code and name = p_name) then
      raise exception 'Já tem alguém com esse nome na sala. Escolha outro.';
    end if;
    if (select count(*) from room_players where room_code = p_code) >= 100 then
      raise exception 'A sala está cheia.';
    end if;
    insert into room_players (room_code, name, secret) values (p_code, p_name, p_secret) returning id into v_id;
  end if;
  return json_build_object('id', v_id, 'quiz_id', r.quiz_id, 'status', r.status);
end $$;

create or replace function public.room_state(p_code text)
returns json language sql stable security definer set search_path = public as $$
  select json_build_object(
    'status', r.status,
    'quiz_id', r.quiz_id,
    'players', coalesce((
      select json_agg(json_build_object(
        'id', p.id, 'name', p.name, 'points', p.points, 'correct', p.correct,
        'answered', p.answered, 'finished', p.finished) order by p.points desc, p.joined_at)
      from room_players p where p.room_code = r.code and not p.kicked), '[]'::json))
  from rooms r where r.code = p_code;
$$;

create or replace function public.update_progress(p_id bigint, p_secret text, p_points int, p_correct int, p_answered int, p_finished boolean)
returns void language sql security definer set search_path = public as $$
  update room_players p
     set points = p_points, correct = p_correct, answered = p_answered, finished = p_finished
   where p.id = p_id and p.secret = p_secret and not p.kicked
     and exists (select 1 from rooms r where r.code = p.room_code and r.status = 'playing');
$$;

create or replace function public.set_room_status(p_code text, p_secret text, p_status text)
returns void language plpgsql security definer set search_path = public as $$
begin
  update rooms
     set status = p_status,
         started_at = case when p_status = 'playing' then coalesce(started_at, now()) else started_at end
   where code = p_code and host_secret = p_secret;
  if not found then raise exception 'Sala não encontrada ou você não é o anfitrião.'; end if;
end $$;

create or replace function public.kick_player(p_code text, p_secret text, p_id bigint)
returns void language sql security definer set search_path = public as $$
  update room_players set kicked = true
   where id = p_id and room_code = p_code
     and exists (select 1 from rooms where code = p_code and host_secret = p_secret);
$$;

grant execute on function public.create_room(text, text)                              to anon, authenticated;
grant execute on function public.join_room(text, text, text)                           to anon, authenticated;
grant execute on function public.room_state(text)                                      to anon, authenticated;
grant execute on function public.update_progress(bigint, text, int, int, int, boolean) to anon, authenticated;
grant execute on function public.set_room_status(text, text, text)                     to anon, authenticated;
grant execute on function public.kick_player(text, text, bigint)                       to anon, authenticated;

notify pgrst, 'reload schema';
