-- Two things the first version got wrong, both found while testing as two people:
-- a removed person could come back with the old link, and their decisions lost their name, just when it matters who agreed.
-- Now a person who leaves loses all access and the link changes, but the record still says who decided.
-- The name goes away with the account ("on delete cascade" above).
alter table public.members add column left_at timestamptz;

create or replace function private.my_teams() returns setof uuid language sql stable security definer set search_path = ''
  as $$ select team_id from public.members where user_id = (select auth.uid()) and left_at is null $$;
create or replace function private.my_workbooks() returns setof uuid language sql stable security definer set search_path = ''
  as $$ select w.id from public.workbooks w join public.members m on m.team_id = w.team_id where m.user_id = (select auth.uid()) and m.left_at is null $$;

drop policy "leave or be removed" on public.members;
revoke delete on public.members from authenticated;

-- A member may leave, the owner may remove anybody else. The owner cannot leave: they delete the team.
create function public.remove_member(team uuid, person text) returns void language plpgsql security definer set search_path = '' as $$
declare me text := auth.uid(); mine boolean;
begin
  if me is null or not exists (select 1 from public.members where team_id = team and user_id = me and left_at is null) then raise exception 'not your team' using errcode = '42501'; end if;
  select coalesce(owner_id = me, false) into mine from public.teams where id = team;
  if mine = (person = me) then raise exception 'not allowed' using errcode = '42501'; end if;
  update public.members set left_at = now() where team_id = team and user_id = person and left_at is null;
  update public.invites set code = replace(gen_random_uuid()::text, '-', ''), expires_at = now() + interval '14 days' where team_id = team;
end $$;

create or replace function public.join_team(invite text, my_name text) returns uuid language plpgsql security definer set search_path = '' as $$
declare me text := auth.uid(); t uuid;
begin
  if me is null then raise exception 'sign in first' using errcode = '42501'; end if;
  select team_id into t from public.invites where code = invite and expires_at > now();
  if t is null then raise exception 'this link no longer works' using errcode = 'P0002'; end if;
  insert into public.members (team_id, user_id, name) values (t, me, btrim(my_name))
    on conflict (team_id, user_id) do update set left_at = null, name = excluded.name where members.left_at is not null;
  return t;
end $$;

create or replace function public.new_invite(team uuid) returns text language plpgsql security definer set search_path = '' as $$
declare c text;
begin
  if not exists (select 1 from public.members where team_id = team and user_id = auth.uid() and left_at is null) then raise exception 'not your team' using errcode = '42501'; end if;
  insert into public.invites (team_id) values (team)
    on conflict (team_id) do update set code = replace(gen_random_uuid()::text, '-', ''), expires_at = now() + interval '14 days'
    returning code into c;
  return c;
end $$;

revoke execute on function public.remove_member(uuid, text) from public, anon;
grant execute on function public.remove_member(uuid, text) to authenticated;
