-- Security upgrade: the database, not the browser, decides who can see and change what.
--
-- Before this, the app's public key could read and change every table, and the session
-- access codes were sent to every browser that opened a session link.
--
-- After this:
--   * Every browser signs in anonymously (Supabase "Allow anonymous sign-ins" must be ON).
--   * Typing the right code calls join_session(), which remembers that this browser
--     may use that session as a tester or developer. Rules on every table check that.
--   * Codes and the report key live in session_secrets, which only admins can read.
--   * check_admin_code() marks the browser as an admin when the code is right.
--   * The live report (api/report.js) reads through report_bundle(), which checks the key.
--
-- Run once in the Supabase SQL Editor. Safe to re-run.

begin;

-- ─── 1. New tables ──────────────────────────────────────────────────────────

create table if not exists public.session_secrets (
  session_id uuid primary key references public.sessions(id) on delete cascade,
  tester_code text not null default '',
  developer_code text not null default '',
  report_key text
);

-- Move the codes and report key out of sessions (only on the first run).
do $$
begin
  if exists (select 1 from information_schema.columns
             where table_schema = 'public' and table_name = 'sessions' and column_name = 'tester_code') then
    alter table public.sessions add column if not exists report_key text;
    insert into public.session_secrets (session_id, tester_code, developer_code, report_key)
    select id, coalesce(tester_code, ''), coalesce(developer_code, ''), report_key from public.sessions
    on conflict (session_id) do nothing;
    alter table public.sessions drop column tester_code, drop column developer_code, drop column report_key;
  end if;
end $$;

-- Which signed-in browser may use which session, and in which role.
create table if not exists public.session_access (
  user_id uuid not null references auth.users(id) on delete cascade,
  session_id uuid not null references public.sessions(id) on delete cascade,
  role text not null check (role in ('tester', 'dev', 'viewer')),
  granted_at timestamptz not null default now(),
  primary key (user_id, session_id, role)
);
create index if not exists session_access_session_idx on public.session_access (session_id);

-- Browsers that entered the admin code.
create table if not exists public.app_admins (
  user_id uuid primary key references auth.users(id) on delete cascade,
  granted_at timestamptz not null default now()
);

-- Wrong-code attempts, to slow down guessing.
create table if not exists public.code_attempts (
  id bigint generated always as identity primary key,
  kind text not null,              -- 'admin' | 'session'
  session_id uuid,
  at timestamptz not null default now()
);
create index if not exists code_attempts_recent_idx on public.code_attempts (kind, session_id, at);

-- ─── 2. Helper checks used by the rules ─────────────────────────────────────

create or replace function public.is_admin() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from app_admins where user_id = auth.uid());
$$;

create or replace function public.can_read(sid uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select is_admin() or exists (
    select 1 from session_access where user_id = auth.uid() and session_id = sid
  );
$$;

create or replace function public.can_write(sid uuid) returns boolean
language sql stable security definer set search_path = public as $$
  select is_admin() or exists (
    select 1 from session_access where user_id = auth.uid() and session_id = sid and role in ('tester', 'dev')
  );
$$;

-- First folder of a storage path is the session id ("<session id>/...").
create or replace function public.path_session(p text) returns uuid
language sql immutable as $$
  select case when split_part(p, '/', 1) ~* '^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$'
              then split_part(p, '/', 1)::uuid end;
$$;

-- ─── 3. Functions the app calls ─────────────────────────────────────────────

-- Admin code: true when right, and remembers this browser as an admin.
-- After 20 wrong tries in 15 minutes it refuses everything for a while.
create or replace function public.check_admin_code(code text) returns boolean
language plpgsql volatile security definer set search_path = public as $$
declare
  ok boolean;
begin
  if auth.uid() is null then
    return false;
  end if;
  if (select count(*) from code_attempts where kind = 'admin' and at > now() - interval '15 minutes') >= 20 then
    raise exception 'Too many wrong codes. Wait 15 minutes and try again.';
  end if;
  select exists (select 1 from app_settings where key = 'admin_code' and value = btrim(coalesce(code, ''))) into ok;
  if ok then
    insert into app_admins (user_id) values (auth.uid()) on conflict do nothing;
  else
    insert into code_attempts (kind) values ('admin');
    perform pg_sleep(1);
  end if;
  return ok;
end;
$$;

-- "Lock" on the admin page: this browser stops being an admin.
create or replace function public.admin_sign_out() returns void
language sql volatile security definer set search_path = public as $$
  delete from app_admins where user_id = auth.uid();
$$;

-- What the sign-in screen may show before a code is entered (no codes, no data).
create or replace function public.session_entry(sid uuid) returns jsonb
language sql stable security definer set search_path = public as $$
  select jsonb_build_object(
    'id', s.id,
    'name', s.name,
    'short_name', s.short_name,
    'created_at', s.created_at,
    'testers', coalesce(s.testers, '[]'::jsonb),
    'developers', coalesce(s.developers, '[]'::jsonb),
    'tester_code_required', s.tester_code_required,
    'developer_code_required', s.developer_code_required
  )
  from sessions s where s.id = sid;
$$;

-- Enter a session as tester ('tester') or developer ('dev').
-- When that role needs no code, any code (or none) is accepted.
create or replace function public.join_session(sid uuid, as_role text, code text default null) returns boolean
language plpgsql volatile security definer set search_path = public as $$
declare
  need boolean;
  real_code text;
  ok boolean;
begin
  if auth.uid() is null or as_role not in ('tester', 'dev') then
    return false;
  end if;
  select case when as_role = 'tester' then s.tester_code_required else s.developer_code_required end
    into need from sessions s where s.id = sid;
  if not found then
    return false;
  end if;
  if need then
    if (select count(*) from code_attempts
        where kind = 'session' and session_id = sid and at > now() - interval '15 minutes') >= 20 then
      raise exception 'Too many wrong codes. Wait 15 minutes and try again.';
    end if;
    select case when as_role = 'tester' then tester_code else developer_code end
      into real_code from session_secrets where session_id = sid;
    ok := coalesce(btrim(real_code), '') <> '' and btrim(coalesce(code, '')) = btrim(real_code);
  else
    ok := true;
  end if;
  if ok then
    insert into session_access (user_id, session_id, role) values (auth.uid(), sid, as_role) on conflict do nothing;
  else
    insert into code_attempts (kind, session_id) values ('session', sid);
    perform pg_sleep(1);
  end if;
  return ok;
end;
$$;

-- Read-only overview link (?key=...): lets this browser read the session.
create or replace function public.join_report(sid uuid, key text) returns boolean
language plpgsql volatile security definer set search_path = public as $$
declare
  k text;
begin
  if auth.uid() is null then
    return false;
  end if;
  select report_key into k from session_secrets where session_id = sid;
  if k is null or length(k) < 20 or key is distinct from k then
    return false;
  end if;
  insert into session_access (user_id, session_id, role) values (auth.uid(), sid, 'viewer') on conflict do nothing;
  return true;
end;
$$;

-- Roles this browser has in a session: e.g. {tester}, {admin}, or {}.
create or replace function public.my_access(sid uuid) returns text[]
language sql stable security definer set search_path = public as $$
  select coalesce(array_agg(role), '{}') from (
    select 'admin' as role where is_admin()
    union all
    select role from session_access where user_id = auth.uid() and session_id = sid
  ) r;
$$;

-- The report key, for people already let into the session (their portals link to the overview).
create or replace function public.session_report_key(sid uuid) returns text
language sql stable security definer set search_path = public as $$
  select report_key from session_secrets where session_id = sid and can_read(sid);
$$;

-- Everything the live report needs, only with the right report key. Used by api/report.js.
create or replace function public.report_bundle(sid uuid, key text) returns jsonb
language plpgsql stable security definer set search_path = public as $$
declare
  k text;
begin
  select report_key into k from session_secrets where session_id = sid;
  if k is null or length(k) < 20 or key is distinct from k then
    return null;
  end if;
  return jsonb_build_object(
    'session', (select to_jsonb(s) from sessions s where s.id = sid),
    'tests', coalesce((select jsonb_agg(to_jsonb(t) order by t.position) from test_cases t where t.session_id = sid), '[]'::jsonb),
    'findings', coalesce((select jsonb_agg(to_jsonb(f)) from findings f where f.session_id = sid), '[]'::jsonb),
    'marks', coalesce((select jsonb_agg(to_jsonb(m)) from done_marks m where m.session_id = sid), '[]'::jsonb),
    'step_replies', coalesce((select jsonb_agg(to_jsonb(d)) from dev_step_notes d where d.session_id = sid), '[]'::jsonb),
    'others', coalesce((select jsonb_agg(to_jsonb(o) order by o.created_at) from other_findings o where o.session_id = sid), '[]'::jsonb)
  );
end;
$$;

-- Who may call which function.
revoke all on function public.is_admin() from public;
revoke all on function public.can_read(uuid) from public;
revoke all on function public.can_write(uuid) from public;
revoke all on function public.check_admin_code(text) from public;
revoke all on function public.admin_sign_out() from public;
revoke all on function public.session_entry(uuid) from public;
revoke all on function public.join_session(uuid, text, text) from public;
revoke all on function public.join_report(uuid, text) from public;
revoke all on function public.my_access(uuid) from public;
revoke all on function public.report_bundle(uuid, text) from public;
revoke all on function public.session_report_key(uuid) from public;
grant execute on function public.is_admin(), public.can_read(uuid), public.can_write(uuid),
  public.check_admin_code(text), public.admin_sign_out(), public.session_entry(uuid),
  public.join_session(uuid, text, text), public.join_report(uuid, text), public.my_access(uuid),
  public.session_report_key(uuid)
  to authenticated;
grant execute on function public.report_bundle(uuid, text) to anon, authenticated;

-- ─── 4. Triggers ────────────────────────────────────────────────────────────

-- A new code (or report key) signs out everyone who used the old one.
create or replace function public.revoke_on_secret_change() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if new.tester_code is distinct from old.tester_code then
    delete from session_access where session_id = new.session_id and role = 'tester';
  end if;
  if new.developer_code is distinct from old.developer_code then
    delete from session_access where session_id = new.session_id and role = 'dev';
  end if;
  if new.report_key is distinct from old.report_key then
    delete from session_access where session_id = new.session_id and role = 'viewer';
  end if;
  return new;
end;
$$;
drop trigger if exists revoke_on_secret_change on public.session_secrets;
create trigger revoke_on_secret_change after update on public.session_secrets
  for each row execute function public.revoke_on_secret_change();

-- Turning a code back on signs out people who came in without one.
-- Testers and developers may only add names to the session's lists; everything else is admin-only.
create or replace function public.guard_session_update() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null and not is_admin()
     and (to_jsonb(new) - 'testers' - 'developers') is distinct from (to_jsonb(old) - 'testers' - 'developers') then
    raise exception 'Only an admin can change this session';
  end if;
  if new.tester_code_required and not old.tester_code_required then
    delete from session_access where session_id = new.id and role = 'tester';
  end if;
  if new.developer_code_required and not old.developer_code_required then
    delete from session_access where session_id = new.id and role = 'dev';
  end if;
  return new;
end;
$$;
drop trigger if exists guard_session_update on public.sessions;
create trigger guard_session_update before update on public.sessions
  for each row execute function public.guard_session_update();

-- ─── 5. Table rules ─────────────────────────────────────────────────────────

-- Nobody uses the public key directly any more: every browser signs in first.
revoke all on public.sessions, public.test_cases, public.findings, public.done_marks, public.dev_step_notes,
  public.other_findings, public.pings, public.app_settings, public.session_secrets, public.session_access,
  public.app_admins, public.code_attempts from anon;
revoke all on public.app_settings, public.session_access, public.app_admins, public.code_attempts from authenticated;
revoke truncate, references, trigger on public.sessions, public.test_cases, public.findings, public.done_marks,
  public.dev_step_notes, public.other_findings, public.pings, public.session_secrets from authenticated;
grant select, insert, update, delete on public.sessions, public.test_cases, public.findings, public.done_marks,
  public.dev_step_notes, public.other_findings, public.pings, public.session_secrets to authenticated;

alter table public.sessions enable row level security;
alter table public.test_cases enable row level security;
alter table public.findings enable row level security;
alter table public.done_marks enable row level security;
alter table public.dev_step_notes enable row level security;
alter table public.other_findings enable row level security;
alter table public.pings enable row level security;
alter table public.app_settings enable row level security;
alter table public.session_secrets enable row level security;
alter table public.session_access enable row level security;
alter table public.app_admins enable row level security;
alter table public.code_attempts enable row level security;

-- Old "anyone can do anything" rules.
drop policy if exists "dev_step_notes app access" on public.dev_step_notes;
drop policy if exists "other_findings app access" on public.other_findings;

-- sessions: read if let in; testers/devs may add their name; admins do the rest.
drop policy if exists "sessions read" on public.sessions;
drop policy if exists "sessions add" on public.sessions;
drop policy if exists "sessions change" on public.sessions;
drop policy if exists "sessions remove" on public.sessions;
create policy "sessions read" on public.sessions for select to authenticated using (public.can_read(id));
create policy "sessions add" on public.sessions for insert to authenticated with check (public.is_admin());
create policy "sessions change" on public.sessions for update to authenticated
  using (public.can_write(id)) with check (public.can_write(id));
create policy "sessions remove" on public.sessions for delete to authenticated using (public.is_admin());

-- test_cases: read if let in; only admins change them.
drop policy if exists "test_cases read" on public.test_cases;
drop policy if exists "test_cases admin" on public.test_cases;
create policy "test_cases read" on public.test_cases for select to authenticated using (public.can_read(session_id));
create policy "test_cases admin" on public.test_cases for all to authenticated
  using (public.is_admin()) with check (public.is_admin());

-- Work tables: read if let in; testers, developers and admins write.
do $$
declare
  t text;
begin
  foreach t in array array['findings', 'done_marks', 'dev_step_notes', 'other_findings', 'pings'] loop
    execute format('drop policy if exists %I on public.%I', t || ' read', t);
    execute format('drop policy if exists %I on public.%I', t || ' write', t);
    execute format('create policy %I on public.%I for select to authenticated using (public.can_read(session_id))',
                   t || ' read', t);
    execute format('create policy %I on public.%I for all to authenticated using (public.can_write(session_id)) with check (public.can_write(session_id))',
                   t || ' write', t);
  end loop;
end $$;

-- session_secrets: admins only.
drop policy if exists "session_secrets admin" on public.session_secrets;
create policy "session_secrets admin" on public.session_secrets for all to authenticated
  using (public.is_admin()) with check (public.is_admin());

-- app_settings, session_access, app_admins, code_attempts: no rules = no direct access.

-- ─── 6. File storage ────────────────────────────────────────────────────────
-- Files stay viewable by link (the buckets are public; links contain long random ids).
-- Uploading and deleting now needs access to the session the file belongs to.

drop policy if exists "screenshots anon insert" on storage.objects;
drop policy if exists "screenshots anon delete" on storage.objects;
drop policy if exists "session-files anon insert" on storage.objects;
drop policy if exists "session-files anon delete" on storage.objects;
drop policy if exists "app files read" on storage.objects;
drop policy if exists "app files add" on storage.objects;
drop policy if exists "app files change" on storage.objects;
drop policy if exists "app files remove" on storage.objects;
create policy "app files read" on storage.objects for select to authenticated
  using (bucket_id in ('screenshots', 'session-files') and public.can_read(public.path_session(name)));
create policy "app files add" on storage.objects for insert to authenticated
  with check (bucket_id in ('screenshots', 'session-files') and public.can_write(public.path_session(name)));
create policy "app files change" on storage.objects for update to authenticated
  using (bucket_id in ('screenshots', 'session-files') and public.can_write(public.path_session(name)));
create policy "app files remove" on storage.objects for delete to authenticated
  using (bucket_id in ('screenshots', 'session-files') and public.can_write(public.path_session(name)));

commit;
