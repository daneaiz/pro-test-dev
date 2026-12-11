-- Discussion thread per test case (design: docs/superpowers/specs/2026-12-10-discussion-thread-design.md).
--
-- One conversation per test case, private to the session's testers, developers and admins
-- (report-link viewers can't read it). Messages are posted directly; editing, deleting,
-- read tracking and unread counts go through the functions below. Status changes are added
-- to the thread by triggers on findings and done_marks.
--
-- Needs security-upgrade.sql first. Run once in the Supabase SQL Editor. Safe to re-run.
-- Release order: apply this BEFORE publishing the app version that shows discussions.

begin;

-- ─── Tables ─────────────────────────────────────────────────────────────────

-- The status-line trigger reads done_marks.fix_stage, which older databases may not have yet.
alter table public.done_marks add column if not exists fix_stage text;

create table if not exists public.test_case_messages (
  id uuid primary key default gen_random_uuid(),
  session_id uuid not null references public.sessions(id) on delete cascade,
  test_case_id uuid not null references public.test_cases(id) on delete cascade,
  author_name text not null,
  author_role text not null check (author_role in ('tester', 'dev')),
  author_user_id uuid default auth.uid(),
  about_tester text,
  body text not null default '',
  kind text not null default 'message' check (kind in ('message', 'system')),
  created_at timestamptz not null default now(),
  edited_at timestamptz,
  deleted_at timestamptz
);
create index if not exists test_case_messages_test_idx on public.test_case_messages (test_case_id, created_at);
create index if not exists test_case_messages_session_idx on public.test_case_messages (session_id, created_at);

-- Last time each person (name, lower-cased, + role) opened each thread.
create table if not exists public.test_case_reads (
  session_id uuid not null references public.sessions(id) on delete cascade,
  test_case_id uuid not null references public.test_cases(id) on delete cascade,
  reader_name text not null,
  reader_role text not null,
  last_read_at timestamptz not null default now(),
  primary key (test_case_id, reader_name, reader_role)
);

-- Messages from before this moment never count as unread for someone who hasn't opened the thread.
insert into public.app_settings (key, value) values ('discussion_launched_at', now()::text)
on conflict (key) do nothing;

-- ─── Helpers ────────────────────────────────────────────────────────────────

-- Does this browser have a tester/developer seat in the session (not just admin or viewer)?
create or replace function public.has_session_role(sid uuid, want text) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (
    select 1 from session_access
    where user_id = auth.uid() and session_id = sid and (role = want or (want = 'any' and role in ('tester', 'dev')))
  );
$$;

create or replace function public.test_in_session(tcid uuid, sid uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from test_cases where id = tcid and session_id = sid);
$$;

-- New messages always start "now", unedited and not deleted, whatever the browser sent.
create or replace function public.discussion_before_insert() returns trigger
language plpgsql as $$
begin
  if new.kind = 'message' then
    new.created_at := now();
    new.edited_at := null;
    new.deleted_at := null;
  end if;
  return new;
end;
$$;
drop trigger if exists discussion_before_insert on public.test_case_messages;
create trigger discussion_before_insert before insert on public.test_case_messages
  for each row execute function public.discussion_before_insert();

-- ─── Rules ──────────────────────────────────────────────────────────────────

alter table public.test_case_messages enable row level security;
alter table public.test_case_reads enable row level security;
revoke all on public.test_case_messages, public.test_case_reads from anon, authenticated;
grant select, insert on public.test_case_messages to authenticated;

drop policy if exists "messages read" on public.test_case_messages;
drop policy if exists "messages post" on public.test_case_messages;
create policy "messages read" on public.test_case_messages for select to authenticated
  using (public.can_write(session_id));
create policy "messages post" on public.test_case_messages for insert to authenticated
  with check (
    kind = 'message'
    and author_user_id = auth.uid()
    -- A tester/developer seat, or an admin using the tester/developer screens.
    and (public.has_session_role(session_id, author_role) or public.is_admin())
    and public.test_in_session(test_case_id, session_id)
    and body ~ '\S'
    and length(body) <= 4000
  );
-- No update/delete rules: changes go through discussion_edit / discussion_delete.
-- test_case_reads has no rules: only the functions below touch it.

-- ─── Functions the app calls ────────────────────────────────────────────────

create or replace function public.discussion_edit(msg_id uuid, new_body text) returns void
language plpgsql volatile security definer set search_path = public as $$
declare
  m test_case_messages%rowtype;
begin
  select * into m from test_case_messages where id = msg_id;
  if not found or m.kind <> 'message' or m.author_user_id is distinct from auth.uid() or not can_write(m.session_id) then
    raise exception 'You can only edit your own message';
  end if;
  if m.deleted_at is not null then
    raise exception 'This message was deleted';
  end if;
  if m.created_at < now() - interval '5 minutes' then
    raise exception 'Messages can only be edited for 5 minutes';
  end if;
  if coalesce(new_body, '') !~ '\S' then
    raise exception 'Write a message first.';
  end if;
  if length(new_body) > 4000 then
    raise exception 'Keep it under 4,000 characters.';
  end if;
  update test_case_messages set body = new_body, edited_at = now() where id = msg_id;
end;
$$;

create or replace function public.discussion_delete(msg_id uuid) returns void
language plpgsql volatile security definer set search_path = public as $$
declare
  m test_case_messages%rowtype;
begin
  select * into m from test_case_messages where id = msg_id;
  if not found or m.kind <> 'message' or m.author_user_id is distinct from auth.uid() or not can_write(m.session_id) then
    raise exception 'You can only delete your own message';
  end if;
  if m.deleted_at is null then
    update test_case_messages set body = '', deleted_at = now() where id = msg_id;
  end if;
end;
$$;

create or replace function public.discussion_mark_read(sid uuid, tcid uuid, reader text, reader_role text) returns void
language plpgsql volatile security definer set search_path = public as $$
#variable_conflict use_column
begin
  if not can_write(sid) or not test_in_session(tcid, sid) then
    raise exception 'No access to this session';
  end if;
  insert into test_case_reads (session_id, test_case_id, reader_name, reader_role, last_read_at)
  values (sid, tcid, lower(btrim(reader)), discussion_mark_read.reader_role, now())
  on conflict (test_case_id, reader_name, reader_role) do update set last_read_at = excluded.last_read_at;
end;
$$;

-- Unread real messages per test, for one person. Leaves out status lines, deleted messages and
-- the person's own messages; before their first visit only counts messages after launch.
create or replace function public.discussion_unread(sid uuid, reader text, reader_role text)
returns table (test_case_id uuid, unread int)
language sql stable security definer set search_path = public as $$
  select m.test_case_id, count(*)::int
  from test_case_messages m
  left join test_case_reads r
    on r.test_case_id = m.test_case_id
   and r.reader_name = lower(btrim(discussion_unread.reader))
   and r.reader_role = discussion_unread.reader_role
  where can_write(discussion_unread.sid)
    and m.session_id = discussion_unread.sid
    and m.kind = 'message'
    and m.deleted_at is null
    and lower(btrim(m.author_name)) <> lower(btrim(discussion_unread.reader))
    and m.created_at > coalesce(
      r.last_read_at,
      (select value::timestamptz from app_settings where key = 'discussion_launched_at'),
      '-infinity'::timestamptz)
  group by m.test_case_id;
$$;

revoke all on function public.has_session_role(uuid, text), public.test_in_session(uuid, uuid),
  public.discussion_edit(uuid, text), public.discussion_delete(uuid),
  public.discussion_mark_read(uuid, uuid, text, text), public.discussion_unread(uuid, text, text) from public, anon;
grant execute on function public.has_session_role(uuid, text), public.test_in_session(uuid, uuid),
  public.discussion_edit(uuid, text), public.discussion_delete(uuid),
  public.discussion_mark_read(uuid, uuid, text, text), public.discussion_unread(uuid, text, text) to authenticated;

-- ─── Status lines ───────────────────────────────────────────────────────────

-- Adds a status line, or updates the newest one if the same person changed it within 2 minutes.
create or replace function public.discussion_status_line(sid uuid, tcid uuid, who text, who_role text, about text, what text)
returns void
language plpgsql volatile security definer set search_path = public as $$
declare
  last_line test_case_messages%rowtype;
begin
  select * into last_line from test_case_messages
   where test_case_id = tcid and kind = 'system'
   order by created_at desc limit 1;
  if found and last_line.author_name = who and last_line.created_at > now() - interval '2 minutes' then
    update test_case_messages set body = what, about_tester = about, created_at = now() where id = last_line.id;
  else
    insert into test_case_messages (session_id, test_case_id, author_name, author_role, author_user_id, about_tester, body, kind)
    values (sid, tcid, who, who_role, auth.uid(), about, what, 'system');
  end if;
end;
$$;
-- Only the triggers below may call this; Supabase can grant new functions to anon/authenticated by default.
revoke all on function public.discussion_status_line(uuid, uuid, text, text, text, text) from public, anon, authenticated;

-- Tester results. Only changes made from a tester/developer seat (not admin imports) are shown.
create or replace function public.discussion_on_finding() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if not has_session_role(new.session_id, 'any') then
    return new;
  end if;
  if tg_op = 'INSERT' and coalesce(new.status, 'Not Tested') = 'Not Tested' then
    return new;
  end if;
  if tg_op = 'UPDATE' and new.status is not distinct from old.status then
    return new;
  end if;
  perform discussion_status_line(new.session_id, new.test_case_id, new.tester_name, 'tester',
                                 new.tester_name, coalesce(new.status, 'Not Tested'));
  return new;
end;
$$;
drop trigger if exists discussion_on_finding on public.findings;
create trigger discussion_on_finding after insert or update on public.findings
  for each row execute function public.discussion_on_finding();

-- Developer marks: in progress, fixed (not merged / ready to re-test), or mark removed.
create or replace function public.discussion_on_done_mark() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  r done_marks%rowtype;
  what text;
begin
  r := case when tg_op = 'DELETE' then old else new end;
  if not has_session_role(r.session_id, 'any') or not test_in_session(r.test_case_id, r.session_id) then
    return null;
  end if;
  if tg_op = 'UPDATE' and new.status is not distinct from old.status and new.fix_stage is not distinct from old.fix_stage then
    return null;
  end if;
  if tg_op = 'DELETE' or r.status is null then
    -- Only say "removed" when there was a mark to remove (not for a note-only row).
    if tg_op = 'INSERT' or old.status is null then
      return null;
    end if;
    what := 'cleared';
  elsif r.status = 'in_progress' then
    what := 'in_progress';
  elsif r.status = 'fixed' then
    what := case when r.fix_stage = 'not_merged' then 'fixed:not_merged' else 'fixed:ready' end;
  else
    return null;
  end if;
  perform discussion_status_line(r.session_id, r.test_case_id, r.developer_name, 'dev', null, what);
  return null;
end;
$$;
drop trigger if exists discussion_on_done_mark on public.done_marks;
create trigger discussion_on_done_mark after insert or update or delete on public.done_marks
  for each row execute function public.discussion_on_done_mark();

-- ─── Live updates ───────────────────────────────────────────────────────────

do $$
begin
  if not exists (select 1 from pg_publication_tables
                 where pubname = 'supabase_realtime' and schemaname = 'public' and tablename = 'test_case_messages') then
    alter publication supabase_realtime add table public.test_case_messages;
  end if;
end $$;

commit;
