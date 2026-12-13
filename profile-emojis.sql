-- Profile emojis (design: docs/superpowers/specs/2026-12-13-profile-emoji-design.md).
--
-- Each person's picked emoji, per session and role. People without a row get a default
-- emoji worked out from their name in the app, so nothing is stored until someone picks.
--
-- Names aren't accounts, so the database can only check that you hold a tester/developer
-- seat in the session for that role, not that the name is yours. The app only lets you
-- change your own.
--
-- Needs security-upgrade.sql and discussion-threads.sql first. Paste into the Supabase
-- SQL Editor and run. Safe to run more than once.

begin;

create table if not exists public.profile_emojis (
  session_id uuid not null references public.sessions(id) on delete cascade,
  role text not null check (role in ('tester', 'dev')),
  name_key text not null check (name_key = lower(btrim(name_key)) and name_key <> ''),
  emoji text not null check (char_length(emoji) between 1 and 16),
  updated_at timestamptz not null default now(),
  primary key (session_id, role, name_key)
);

alter table public.profile_emojis enable row level security;
revoke all on public.profile_emojis from anon, authenticated;
grant select, insert, update on public.profile_emojis to authenticated;

drop policy if exists "profile emojis read" on public.profile_emojis;
drop policy if exists "profile emojis add" on public.profile_emojis;
drop policy if exists "profile emojis change" on public.profile_emojis;
create policy "profile emojis read" on public.profile_emojis for select to authenticated
  using (public.can_write(session_id));
create policy "profile emojis add" on public.profile_emojis for insert to authenticated
  with check (public.has_session_role(session_id, role) or public.is_admin());
create policy "profile emojis change" on public.profile_emojis for update to authenticated
  using (public.has_session_role(session_id, role) or public.is_admin())
  with check (public.has_session_role(session_id, role) or public.is_admin());

do $$
begin
  if not exists (select 1 from pg_publication_tables
                 where pubname = 'supabase_realtime' and schemaname = 'public' and tablename = 'profile_emojis') then
    alter publication supabase_realtime add table public.profile_emojis;
  end if;
end $$;

commit;
