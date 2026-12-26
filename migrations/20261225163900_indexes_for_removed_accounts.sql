-- Deleting an account looks these two up. `local db lint` asked for the indexes.
create index teams_owner_idx on public.teams (owner_id);
create index workbooks_created_by_idx on public.workbooks (created_by);
