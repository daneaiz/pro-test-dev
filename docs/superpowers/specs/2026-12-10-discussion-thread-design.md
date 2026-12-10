# Discussion thread per test case: design

Date: 2026-12-10
Status: approved by the owner 2026-12-10 (decisions below). Next: build plan.

## Why
Notes are a single text box per tester per test, and developers have one note each in `done_marks`. People use them for back-and-forth, which means editing the same box repeatedly with no record of who said what or when. A conversation needs its own place.

## Goals
- **One Discussion thread per test case**, shared by everyone in the session (testers and developers). Decided by the owner. One thread per tester's result was the alternative; it can be revisited later.
- A clear record of who said what, when.
- People notice new messages meant for them without hunting.

## Non-goals
- Replacing Notes. **Notes stay** as the tester's formal write-up (the part that goes into reports). Discussion is for conversation.
- Replacing developers' step replies (`dev_step_notes`). They stay as they are for now; fold them into threads later only if two places confuse people. (Owner agreed.)
- Threads on "Other findings" (not tied to a test). Not part of this.
- Showing threads on the read-only Test Overview page (`?view=overview`). (Owner decided.)
- Admin moderation. Admins cannot remove other people's messages; each author deletes their own. Admins don't post and get no thread screen in this version. (Owner decided.)
- Migrating existing notes into threads.

## Anti-goals (would make it a failure even if it works)
- Threads drowning in automatic status lines.
- Someone editing or deleting another person's message.
- Weakening the 2026-12-10 security upgrade: no table readable or writable without session access.

## What it does
- Each message shows the author's name, role (tester / developer) and time. Messages posted while viewing a tester's tab are labelled with that tester ("about Tess's result"), so it stays clear whose result is being discussed.
- **@mentions** create pings through the existing `pings` table and bell, using the existing mention box (`MentionTextarea`) and ping flow.
- **Unread badges** in the test list ("2 new").
- **Status changes appear in the thread** as small system lines (e.g. "Ravi marked Fixed, ready to re-test", "Tess marked Fail").
- **Live updates** through Supabase realtime, as pings and findings already use.
- **Edit your own message** within 5 minutes of posting; an edited message shows an "Edited" label. **Delete your own message at any time**; it leaves a "message deleted" line so replies still make sense. (Owner decided.)
- **Threads are private to the team**: testers, developers and admins of the session. People who only hold the report / overview link can never read them. (Owner decided.)
- **Reports**: the live report link (`api/report.js`) never includes the discussion. The in-app export used by testers and developers gets an "Include discussion" tick box, off by default; it only works for people who can already read the threads.

## Decisions (owner approved 2026-12-10)
1. **Step replies unchanged.** See Non-goals.
2. **"Your own message" = the browser that wrote it.** Names aren't logins, so each message stores the anonymous sign-in id (`auth.uid()`) of its author. Only that same sign-in can edit it (within 5 minutes) or delete it (any time); the database enforces this, not just the screen.
3. **Status lines are written by the database** (triggers on `findings.status` and on `done_marks` changes), so none are missed whichever screen made the change. Changes by the same person on the same test within 2 minutes **update the last status line** instead of adding a new one.
4. **Unread is tracked per person's name in the database** (last-read time per session, test case, name and role), so badges are right on any device.
5. **Test Overview page shows no threads.** See Non-goals.
6. **Private to the team.** Read access to messages and read-tracking uses `can_write(session_id)` (tester, developer, admin), **not** `can_read`, so report-link viewers are excluded at the database level.
7. **No admin removal.** Only the author's own sign-in can edit (within 5 minutes) or delete (any time).

## Builder's calls (settled after review, owner can correct)
- **Release:** the security upgrade is already live (2026-12-10), so this ships as its own SQL file and release, rehearsed on the spare project first.
- **Badges:** count only real messages (kind = message), not status lines and not the reader's own messages. Someone who has never opened a thread counts only messages posted after the feature goes live, so badges don't light up everywhere on day one. Everyone gets badges on every test they can open (no filtering by assigned tester). @mentions keep using the bell.
- **Status lines and imports:** status lines are only written when the change comes from a tester or developer sign-in (the trigger checks the changer has tester/dev access to the session). Admin-only browsers (spreadsheet imports, re-syncs) make no status lines. The line names the person from the row (`tester_name` / `developer_name`).

## Approaches considered
- **Status lines from the database (chosen)** vs. from the app after each click. The app route misses changes made in other places (bulk actions, retest-ready dialogs, imports) and can't reliably collapse quick changes. Database triggers see every change.
- **Unread per name in the database (chosen)** vs. per browser in local storage. Local storage is simpler but wrong as soon as someone uses a second device or browser.
- **Ownership by sign-in id (chosen)** vs. by author name. Name-based ownership would let anyone who picks the same name edit someone else's messages.

## Constraints
- Must follow the security pattern from the 2026-12-10 upgrade (`security-upgrade.sql`): row level security on, policies using `can_read(session_id)` / `can_write(session_id)`; nothing granted to `anon`; added to the `supabase_realtime` publication.
- The app is one large file (`test-case-collaborator.jsx`) built into `index.html` by `npm run build`; database changes ship as a SQL file the owner (or Claude, with access) runs once in Supabase.
- Release the same way as the security upgrade: rehearse on the spare project (jtsrinqalhssefdozzdn), then apply SQL to live and push.

## Notes for the builder
- New table, e.g. `test_case_messages`: id, session id, test case id, author name, author role (tester/dev), author user id (default `auth.uid()`), about-tester name (nullable), body, kind (message/system), created / edited / deleted times. Cascade-delete with the session and test case.
- Read tracking table, e.g. `test_case_reads`: session id, test case id, reader name, reader role, last read time; primary key on (test case id, reader name, reader role).
- Edit/delete rule in the database: changes allowed only for kind = message and author user id = `auth.uid()`. Editing the body: only within 5 minutes of creation, sets the edited time (shown as "Edited"). Deleting: any time, a soft delete (set deleted time, clear body); a deleted message can't be edited or restored.
- Status-line triggers must be `security definer` and should name the person from the row (`findings.tester_name`, `done_marks.developer_name`).
- Reports: `report_bundle()` is **not** changed and never returns messages. The in-app export reads messages through the normal (team-only) rules when "Include discussion" is ticked.
