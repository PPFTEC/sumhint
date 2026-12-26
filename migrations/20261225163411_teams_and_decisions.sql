-- What a team decided about the typed numbers in its spreadsheets. The spreadsheet itself is never stored:
-- only its file name, the cell, the typed value, what the formula gave, the reason, who and when.

create table public.teams (
  id         uuid primary key default gen_random_uuid(),
  name       text not null check (char_length(btrim(name)) between 1 and 80),
  owner_id   text references auth."user"(id) on delete set null,
  created_at timestamptz not null default now()
);

create table public.members (
  team_id   uuid not null references public.teams(id) on delete cascade,
  user_id   text not null references auth."user"(id) on delete cascade,
  name      text not null check (char_length(btrim(name)) between 1 and 60),
  joined_at timestamptz not null default now(),
  primary key (team_id, user_id)
);
create index members_user_idx on public.members (user_id);

-- One link per team. A new link replaces the old one.
create table public.invites (
  team_id    uuid primary key references public.teams(id) on delete cascade,
  code       text not null unique default replace(gen_random_uuid()::text, '-', ''),
  expires_at timestamptz not null default now() + interval '14 days'
);

create table public.workbooks (
  id         uuid primary key default gen_random_uuid(),
  team_id    uuid not null references public.teams(id) on delete cascade,
  name       text not null check (char_length(name) between 1 and 255),
  created_by text default auth.uid() references auth."user"(id) on delete set null,
  created_at timestamptz not null default now()
);
create index workbooks_team_idx on public.workbooks (team_id);

-- A decision is only ever added. Changing one's mind is a new row, so nobody can rewrite who agreed to what.
create table public.decisions (
  id          bigint generated always as identity primary key,
  workbook_id uuid not null references public.workbooks(id) on delete cascade,
  cell        text not null check (char_length(cell) between 1 and 120),
  kind        text not null check (kind in ('kept', 'undone')),
  typed       jsonb check (octet_length(typed::text) <= 4000),
  gave        jsonb check (octet_length(gave::text) <= 4000),
  reason      text not null default '' check (char_length(reason) <= 200),
  by_user     text default auth.uid() references auth."user"(id) on delete set null,
  at          timestamptz not null default now(),
  check (kind = 'undone' or char_length(btrim(reason)) > 0)
);
create index decisions_workbook_idx on public.decisions (workbook_id, id);
create index decisions_user_idx on public.decisions (by_user);

-- A policy on members cannot read members itself, so these two read it for the caller. The Data API does not serve this schema.
create schema private;
create function private.my_teams() returns setof uuid language sql stable security definer set search_path = ''
  as $$ select team_id from public.members where user_id = (select auth.uid()) $$;
create function private.my_workbooks() returns setof uuid language sql stable security definer set search_path = ''
  as $$ select w.id from public.workbooks w join public.members m on m.team_id = w.team_id where m.user_id = (select auth.uid()) $$;
revoke execute on function private.my_teams(), private.my_workbooks() from public;
grant usage on schema private to authenticated;
grant execute on function private.my_teams(), private.my_workbooks() to authenticated;

alter table public.teams     enable row level security;
alter table public.members   enable row level security;
alter table public.invites   enable row level security;
alter table public.workbooks enable row level security;
alter table public.decisions enable row level security;

create policy "members read their team" on public.teams for select to authenticated using (id in (select private.my_teams()));
create policy "the owner deletes the team" on public.teams for delete to authenticated using (owner_id = (select auth.uid()));

create policy "members see each other" on public.members for select to authenticated using (team_id in (select private.my_teams()));
-- A member may leave, the owner may remove anybody else. The owner cannot leave a team without an owner behind: they delete it.
create policy "leave or be removed" on public.members for delete to authenticated using (
  (user_id = (select auth.uid())) <> exists (select 1 from public.teams t where t.id = team_id and t.owner_id = (select auth.uid()))
);

create policy "members read the link" on public.invites for select to authenticated using (team_id in (select private.my_teams()));

create policy "members read" on public.workbooks for select to authenticated using (team_id in (select private.my_teams()));
create policy "members add" on public.workbooks for insert to authenticated
  with check (team_id in (select private.my_teams()) and created_by = (select auth.uid()));
create policy "the owner deletes" on public.workbooks for delete to authenticated
  using (exists (select 1 from public.teams t where t.id = team_id and t.owner_id = (select auth.uid())));

create policy "members read" on public.decisions for select to authenticated using (workbook_id in (select private.my_workbooks()));
create policy "members add" on public.decisions for insert to authenticated
  with check (workbook_id in (select private.my_workbooks()) and by_user = (select auth.uid()));

-- Who and when are not columns a caller may fill in: they come from the sign-in and the clock.
grant select, delete on public.teams, public.members, public.workbooks to authenticated;
grant select on public.invites, public.decisions to authenticated;
grant insert (team_id, name) on public.workbooks to authenticated;
grant insert (workbook_id, cell, kind, typed, gave, reason) on public.decisions to authenticated;

-- These three write where the caller has no right to write directly, so each one checks the caller first.
create function public.create_team(team_name text, my_name text) returns uuid language plpgsql security definer set search_path = '' as $$
declare me text := auth.uid(); t uuid;
begin
  if me is null then raise exception 'sign in first' using errcode = '42501'; end if;
  if (select count(*) from public.teams where owner_id = me) >= 20 then raise exception 'too many teams' using errcode = 'P0001'; end if;
  insert into public.teams (name, owner_id) values (btrim(team_name), me) returning id into t;
  insert into public.members (team_id, user_id, name) values (t, me, btrim(my_name));
  insert into public.invites (team_id) values (t);
  return t;
end $$;

create function public.join_team(invite text, my_name text) returns uuid language plpgsql security definer set search_path = '' as $$
declare me text := auth.uid(); t uuid;
begin
  if me is null then raise exception 'sign in first' using errcode = '42501'; end if;
  select team_id into t from public.invites where code = invite and expires_at > now();
  if t is null then raise exception 'this link no longer works' using errcode = 'P0002'; end if;
  insert into public.members (team_id, user_id, name) values (t, me, btrim(my_name)) on conflict (team_id, user_id) do nothing;
  return t;
end $$;

create function public.new_invite(team uuid) returns text language plpgsql security definer set search_path = '' as $$
declare c text;
begin
  if not exists (select 1 from public.members where team_id = team and user_id = auth.uid()) then raise exception 'not your team' using errcode = '42501'; end if;
  insert into public.invites (team_id) values (team)
    on conflict (team_id) do update set code = replace(gen_random_uuid()::text, '-', ''), expires_at = now() + interval '14 days'
    returning code into c;
  return c;
end $$;

revoke execute on function public.create_team(text, text), public.join_team(text, text), public.new_invite(uuid) from public, anon;
grant execute on function public.create_team(text, text), public.join_team(text, text), public.new_invite(uuid) to authenticated;
