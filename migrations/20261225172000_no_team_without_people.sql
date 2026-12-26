-- When the owner's account is deleted, the member who has been there longest becomes the owner. When nobody is left, the team
-- and its record go too: nobody could read or delete them any more. A leftover team on the local database showed that this was missing.
create function private.after_account_deleted() returns trigger language plpgsql security definer set search_path = '' as $$
declare next text;
begin
  select user_id into next from public.members where team_id = old.team_id and left_at is null order by joined_at, user_id limit 1;
  if next is null then delete from public.teams where id = old.team_id;
  else update public.teams set owner_id = next where id = old.team_id and (owner_id is null or owner_id = old.user_id);
  end if;
  return null;
end $$;
revoke execute on function private.after_account_deleted() from public;
create trigger after_account_deleted after delete on public.members for each row execute function private.after_account_deleted();
delete from public.teams t where not exists (select 1 from public.members m where m.team_id = t.id and m.left_at is null);
