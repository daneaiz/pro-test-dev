# Discussion Thread per Test Case Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** One shared conversation per test case for the testers and developers of a session, with @mentions, unread badges, live updates and automatic status lines.

**Architecture:** Two new tables (`test_case_messages`, `test_case_reads`) with row level security in the 2026-12-10 security pattern, plus database functions for edit, delete, read tracking and unread counts, and triggers that write status lines. The app gets a `DiscussionThread` component in both test detail views and an unread badge in both sidebars. Pure display/rule logic lives in a small module so it can be unit-tested.

**Tech Stack:** React 18 single file (`test-case-collaborator.jsx`) bundled by esbuild (`npm run build` → `index.html`); Supabase (Postgres, RLS, realtime, `@supabase/supabase-js` 2.45); tests with Node's built-in `node:test` (Node 24); `pg` for database fixtures.

**Spec:** `docs/superpowers/specs/2026-12-10-discussion-thread-design.md`

## Global Constraints

- Threads are readable and writable only by `can_write(session_id)` (tester, developer, admin). Never `can_read` (that includes report-link viewers). Nothing granted to `anon`.
- `report_bundle()` and `api/report.js` are not changed; the live report never contains discussion.
- Edit: own message only (same `auth.uid()`), within **5 minutes** of creation, sets `edited_at`; UI shows "Edited".
- Delete: own message only, **any time**; soft delete (set `deleted_at`, body cleared); UI shows "Message deleted"; a deleted message cannot be edited.
- Admins cannot edit or delete others' messages; admins don't post and get no thread screen.
- Status lines: written by database triggers only; only when the changer has `tester` or `dev` access in `session_access` (admin-only browsers and imports make none); same author + same test within **2 minutes** updates the last status line instead of adding one.
- Unread badges count only `kind = 'message'`, not deleted, not written by the reader (name compared case-insensitively), created after the reader's last read or, if never read, after the launch time stored in `app_settings` key `discussion_launched_at`.
- No threads on the Test Overview page (`?view=overview`).
- New tables join the `supabase_realtime` publication.
- All database changes ship in one re-runnable file, `discussion-threads.sql`.

## Review Focus

- **A message with an @mention of a name that is also typed in the middle of a word** (e.g. "@Tess's") — should ping Tess once, using the existing `sendPings` rules. Test: Task 4, step 1 (`mentions in discussion use sendPings field "Discussion"`).
- **Empty or whitespace-only message** — Post button does nothing; database also refuses (`body` must have non-space text). Test: Task 1 (`blank message is refused`).
- **Very long message (e.g. 5,000 characters)** — accepted up to 4,000 characters, refused above with a clear message. Test: Task 1 (`message over 4000 characters is refused`) and Task 2 (`validateBody`).
- **Two people typing at once / a message arriving while editing** — new messages appear live without losing the text being typed. Test: Task 3, step 4 manual check.
- **Tester switching tabs to another tester's result, then posting** — the message is labelled "about <that tester>'s result". Test: Task 2 (`aboutLabel`) and Task 3, step 4 manual check.

---

## File Structure

- Create `discussion-threads.sql` — tables, rules, functions, triggers, realtime. Run once per project (spare, then live).
- Create `discussion-logic.js` — pure helpers used by the app (no React, no Supabase).
- Modify `test-case-collaborator.jsx` — `useDiscussion` hook, `DiscussionThread` component, `useDiscussionUnread` hook, wiring into `TesterTestDetail` (~line 12450), `DevTestDetail` (~line 16420), `TesterSidebar` / `DevSidebar` rows, `ExportIssuesModal` (~line 14250).
- Create `tests/discussion-logic.test.mjs` — unit tests for the helpers.
- Create `tests/db/discussion-db.test.mjs` — database rule tests against the spare project.
- Modify `package.json` — scripts `test`, `test:db`; devDependency `pg@8`.

Test environment for `tests/db/` (never commit values): `SPARE_URL=https://jtsrinqalhssefdozzdn.supabase.co`, `SPARE_KEY=<spare publishable key>`, `SPARE_DB_URL=<spare session-pooler connection string>`. The spare project already has `security-upgrade.sql` applied, anonymous sign-ins on, and admin code `1234`.

---

### Task 1: Database: tables, rules, functions, triggers

**Files:**
- Create: `discussion-threads.sql`
- Create: `tests/db/discussion-db.test.mjs`
- Modify: `package.json` (add `"test:db": "node --test tests/db/"`, devDependency `pg@8`)

**Interfaces:**
- Consumes: `public.can_write(uuid)`, `public.is_admin()`, `public.session_access` from `security-upgrade.sql`.
- Produces:
  - Table `public.test_case_messages(id uuid pk default gen_random_uuid(), session_id uuid not null → sessions on delete cascade, test_case_id uuid not null → test_cases on delete cascade, author_name text not null, author_role text not null check in ('tester','dev'), author_user_id uuid default auth.uid(), about_tester text null, body text not null default '', kind text not null default 'message' check in ('message','system'), created_at timestamptz not null default now(), edited_at timestamptz, deleted_at timestamptz)`; index on `(test_case_id, created_at)` and `(session_id, created_at)`.
  - Table `public.test_case_reads(session_id uuid not null → sessions cascade, test_case_id uuid not null → test_cases cascade, reader_name text not null, reader_role text not null, last_read_at timestamptz not null default now(), primary key (test_case_id, reader_name, reader_role))`. Store `reader_name` lower-cased.
  - `app_settings` row `discussion_launched_at` = now() at first run (`on conflict do nothing`).
  - RLS: messages select `can_write(session_id)`; insert with check `can_write(session_id) and kind = 'message' and author_user_id = auth.uid() and length(btrim(body)) > 0 and length(body) <= 4000 and exists (test case with that id in that session)`; no update/delete policies. `test_case_reads`: no policies (functions only).
  - `discussion_edit(msg_id uuid, new_body text) returns void` — security definer; raises `'You can only edit your own message'`, `'Messages can only be edited for 5 minutes'`, `'This message was deleted'`, or the blank/length errors; sets `body`, `edited_at = now()`.
  - `discussion_delete(msg_id uuid) returns void` — security definer; own message only; sets `deleted_at = now()`, `body = ''`; system lines can't be deleted.
  - `discussion_mark_read(sid uuid, tcid uuid, reader text, reader_role text) returns void` — requires `can_write(sid)`; upserts `last_read_at = now()`.
  - `discussion_unread(sid uuid, reader text, reader_role text) returns table(test_case_id uuid, unread int)` — requires `can_write(sid)`; counts per the Global Constraints rule; only rows with unread > 0.
  - Triggers (security definer): `after insert or update of status on findings` and `after insert or update of status, fix_stage or delete on done_marks` write `kind = 'system'` rows. Body values: findings → the new `status` text (e.g. `Fail`); done_marks → `in_progress`, `fixed:not_merged`, `fixed:ready`, or `cleared` on delete. `author_role` `tester` for findings, `dev` for done_marks; `author_name` from the row; `about_tester` = `findings.tester_name` for findings, null for done_marks. Skip when `auth.uid()` has no `tester`/`dev` row in `session_access` for that session, when an update leaves the value unchanged (`is not distinct from`), and when a new findings row is inserted with status `Not Tested`. Collapse rule: if the newest system row for that test case has the same `author_name` and was created within 2 minutes, update its `body` and `created_at` instead.
  - All grants to `authenticated` only; tables added to `supabase_realtime` (guarded, re-runnable).

- [ ] **Step 1: Write the failing tests** in `tests/db/discussion-db.test.mjs` (node:test). Fixture setup: an admin client (anonymous sign-in + `check_admin_code('1234')`) creates a fresh session with two test cases and secrets (`tester_code` `1357`, `developer_code` `2468`, `report_key` 24+ chars); clients for tester "Tess", second tester "Tom", developer "Dev", report viewer, and a signed-in stranger join accordingly. Teardown deletes the session. Tests:
  - `tester and developer can post and read`; `admin can read`
  - `report viewer cannot read messages`; `stranger cannot read messages`
  - `blank message is refused`; `message over 4000 characters is refused`
  - `cannot post as system`; `cannot post to a test case of another session`
  - `author can edit within 5 minutes and edited_at is set`
  - `author cannot edit after 5 minutes` (use `SPARE_DB_URL` with `pg` to set `created_at = now() - interval '6 minutes'`)
  - `another user cannot edit or delete`; `admin cannot delete someone else's message`
  - `author can delete after 5 minutes; body cleared, deleted_at set`; `deleted message cannot be edited`
  - `tester status change writes one system line "Fail" about Tess`
  - `two status changes within 2 minutes leave one line with the latest status`
  - `admin-only change to findings writes no system line`
  - `saving notes without changing status writes no system line`; `first save with status Not Tested writes no system line`
  - `developer marking ready to retest writes "fixed:ready"; unmarking writes "cleared"`
  - `unread counts only others' messages since last read`; `system lines and deleted messages are not unread`; `mark_read resets the count to 0`; `reader name matching ignores capitals`
  - `before first read, only messages after discussion_launched_at count`

- [ ] **Step 2: Run to verify they fail**
  Run: `SPARE_URL=… SPARE_KEY=… SPARE_DB_URL=… npm run test:db`
  Expected: FAIL (relation "test_case_messages" does not exist).

- [ ] **Step 3: Write `discussion-threads.sql`** to the Interfaces above, wrapped in `begin; … commit;`, every statement re-runnable (`create … if not exists`, `create or replace`, `drop policy/trigger if exists`).

- [ ] **Step 4: Apply it to the spare project twice** (proves re-runnable), e.g. with a 10-line `pg` script reading `SPARE_DB_URL`.
  Expected: both runs end with `COMMIT`, no errors.

- [ ] **Step 5: Run the tests**
  Run: `npm run test:db` (with env vars)
  Expected: all pass.

- [ ] **Step 6: Commit**
```bash
git add discussion-threads.sql tests/db/discussion-db.test.mjs package.json package-lock.json
git commit -m "Add discussion thread tables, rules and status-line triggers"
```

---

### Task 2: Display and rule helpers

**Files:**
- Create: `discussion-logic.js`
- Create: `tests/discussion-logic.test.mjs`
- Modify: `package.json` (add `"test": "node --test tests/*.test.mjs"`)

**Interfaces:**
- Produces (named ES exports):
  - `EDIT_WINDOW_MS = 300000`, `MAX_BODY = 4000`
  - `systemLineText(msg: {author_name, author_role, body}) → string`
  - `canEdit(msg, myUserId: string, nowMs: number) → boolean`
  - `canDelete(msg, myUserId: string) → boolean`
  - `validateBody(text: string) → string | null` (error message or null)
  - `aboutLabel(msg, viewerName: string) → string | null`
  - `unreadMap(rows: {test_case_id, unread}[]) → Record<string, number>`

- [ ] **Step 1: Write the failing tests** in `tests/discussion-logic.test.mjs`:
  - `systemLineText`: `{author_name:"Tess", author_role:"tester", body:"Fail"}` → `"Tess marked Fail"`; `"Not Tested"` → `"Tess cleared the result"`; `"Needs Review"` → `"Tess marked Needs review"`; dev `"in_progress"` → `"Ravi started fixing"`; `"fixed:not_merged"` → `"Ravi marked Fixed (not merged yet)"`; `"fixed:ready"` → `"Ravi marked Fixed, ready to re-test"`; `"cleared"` → `"Ravi removed their fix mark"`.
  - `canEdit`: own, kind message, not deleted, created 4m59s ago → true; 5m01s → false; other user → false; deleted → false; system → false.
  - `canDelete`: own message any age → true; other user → false; already deleted → false; system → false.
  - `validateBody`: `"   "` → `"Write a message first."`; 4,001 chars → `"Keep it under 4,000 characters."`; `"ok"` → null.
  - `aboutLabel`: `about_tester:"Tom"` viewed by `"Tess"` → `"about Tom's result"`; `about_tester:"Tess"` viewed by `"Tess"` → `"about your result"`; null → null.
  - `unreadMap([{test_case_id:"a", unread:2}])` → `{a: 2}`.

- [ ] **Step 2: Run to verify they fail**
  Run: `npm test`
  Expected: FAIL (cannot find module `../discussion-logic.js`).

- [ ] **Step 3: Implement the exports** in `discussion-logic.js`. Tester status words come from the same values as `TESTER_STATUSES` labels (`Not Tested`→cleared, `Pass`, `Fail`, `Blocked`, `Needs Review`→"Needs review").

- [ ] **Step 4: Run the tests**
  Run: `npm test`
  Expected: all pass.

- [ ] **Step 5: Commit**
```bash
git add discussion-logic.js tests/discussion-logic.test.mjs package.json
git commit -m "Add discussion display and rule helpers"
```

---

### Task 3: Thread component and live data

**Files:**
- Modify: `test-case-collaborator.jsx` (import from `./discussion-logic.js` near the top; new code after `sendPings`, ~line 460; render inside `TesterTestDetail` and `DevTestDetail`, below the notes / developer-note area)

**Interfaces:**
- Consumes: Task 1 table and functions; Task 2 exports; existing `sendPings`, `MentionTextarea`, `PeopleContext`, `sessionPeople`.
- Produces:
  - `currentUserId() → Promise<string|null>` (from `supabase.auth.getUser()`, cached)
  - `useDiscussion(sessionId, testCaseId) → { messages, loading, error, post(body, aboutTester), edit(id, body), remove(id) }` — loads ordered by `created_at`; subscribes to `postgres_changes` on `test_case_messages` filtered `test_case_id=eq.<id>` (insert/update/delete) and merges.
  - `<DiscussionThread session testCaseId myName myRole aboutTester onSeen />` — `myRole` is `"tester"` or `"dev"`; calls `discussion_mark_read` when shown and when new messages arrive while open, then `onSeen(testCaseId)`.

- [ ] **Step 1: Add `currentUserId` and `useDiscussion`.** `post` inserts `{session_id, test_case_id, author_name: myName, author_role, about_tester, body}` and then calls `sendPings({ …, field: "Discussion", oldText: "", newText: body, names: sessionPeople(session) })`. `edit`/`remove` call the RPCs and show the database error text on failure.

- [ ] **Step 2: Add `DiscussionThread`.** Header "Discussion"; each message: name, role ("Tester"/"Developer"), relative time, `aboutLabel`, "Edited" when `edited_at`; deleted → grey "Message deleted"; system rows as one small grey line using `systemLineText`. Own messages show "Edit" while `canEdit` (re-checked every 30 s) and "Delete" while `canDelete`; Delete asks with the existing `ConfirmDialog`. Composer: `MentionTextarea`, Post button disabled when `validateBody` returns an error, Ctrl/Cmd+Enter posts; the typed text is kept if posting fails.

- [ ] **Step 3: Render it** in `TesterTestDetail` (`myRole="tester"`, `aboutTester` = the tester tab being viewed, i.e. `viewName || myName`) and `DevTestDetail` (`myRole="dev"`, `aboutTester` = `testerName`). Not in `ManagerView`.

- [ ] **Step 4: Build and check by hand against the spare project.**
  Run: `APP_SUPABASE_URL=https://jtsrinqalhssefdozzdn.supabase.co APP_SUPABASE_KEY=<spare key> node build.mjs`, serve `index.html` on port 3100, open two browsers (tester Tess, developer Dev) on the same test.
  Expected: a post in one appears in the other within ~2 s; "@Dev hello" rings Dev's bell; editing shows "Edited"; Edit disappears after 5 minutes; deleting shows "Message deleted"; marking Fail adds "Tess marked Fail"; typing in the composer is not lost when a message arrives; switching Tess to Tom's tab and posting shows "about Tom's result". Then `git checkout index.html` so the live build is not committed with spare settings.

- [ ] **Step 5: Commit**
```bash
git add test-case-collaborator.jsx
git commit -m "Add discussion thread to tester and developer test views"
```

---

### Task 4: Unread badges and mention check

**Files:**
- Modify: `test-case-collaborator.jsx` (`TesterPortal` ~line 10650, `DevPortal` ~line 13200, row rendering in `TesterSidebar` / `DevSidebar`)

**Interfaces:**
- Consumes: `discussion_unread`, `unreadMap`, `DiscussionThread`'s `onSeen`.
- Produces: `useDiscussionUnread(sessionId, myName, myRole) → { unread: Record<string, number>, seen(testCaseId) }` — loads on mount, refreshes on any `test_case_messages` insert for the session (realtime filter `session_id=eq.<id>`), `seen` sets that test to 0 locally.

- [ ] **Step 1: Write the failing test** in `tests/discussion-logic.test.mjs`: `mentions in discussion use sendPings field "Discussion"` is covered by asserting `newlyMentioned("", "@Tess's notes", ["Tess"])` returns `["Tess"]` — move `newlyMentioned` and `mentionCount` (currently ~line 430–440 of the jsx) into `discussion-logic.js` as named exports and import them back into the jsx unchanged.
  Run: `npm test` → FAIL (export missing).

- [ ] **Step 2: Move the two functions** and re-run `npm test` → PASS.

- [ ] **Step 3: Add `useDiscussionUnread`** in both portals and pass `unread` into the sidebars; each test row shows a small badge "N new" when `unread[test.id] > 0`. Pass `seen` as `onSeen` to `DiscussionThread`.

- [ ] **Step 4: Check by hand** (spare build as in Task 3): Dev posts on T-2 while Tess is on T-1 → Tess's list shows "1 new" on T-2 within ~2 s; opening T-2 clears it; a status change shows no badge; reloading keeps the counts correct.

- [ ] **Step 5: Commit**
```bash
git add discussion-logic.js test-case-collaborator.jsx tests/discussion-logic.test.mjs
git commit -m "Add unread discussion badges to test lists"
```

---

### Task 5: "Include discussion" in the export

**Files:**
- Modify: `test-case-collaborator.jsx` (`ExportIssuesModal`, ~line 14250, and the export builders it calls)

**Interfaces:**
- Consumes: `test_case_messages` (team-only rules), `systemLineText`.
- Produces: a tick box "Include discussion" (unchecked by default) in `ExportIssuesModal`; when ticked, each exported test gets a "Discussion" section listing non-deleted messages as `Name (Tester/Developer), date time: text` and system lines as plain text, oldest first.

- [ ] **Step 1: Add the tick box and the fetch** (`select * from test_case_messages where session_id = … order by created_at`) only when ticked.
- [ ] **Step 2: Add the section** to every format the modal produces (HTML/Word/CSV as present), skipping tests with no messages.
- [ ] **Step 3: Check by hand** (spare build): export with the box off → no "Discussion"; on → messages appear, deleted ones absent; open `api/report` link for the session → no discussion text.
- [ ] **Step 4: Commit**
```bash
git add test-case-collaborator.jsx
git commit -m "Option to include discussion in the export"
```

---

### Task 6: Release

**Files:** none new.

- [ ] **Step 1: Full check on spare:** `npm test` and `npm run test:db` pass; Task 3–5 hand checks pass on a fresh spare build.
- [ ] **Step 2: Rebuild for live:** `npm run build` (no APP_ env vars); confirm `index.html` contains `badylykbhmujmeaysixg` and not `jtsrinq`. Commit `index.html`.
- [ ] **Step 3: At a quiet time, apply `discussion-threads.sql` to the live project** (owner runs it in the Supabase SQL Editor, or Claude with a fresh connection string the owner provides). Expected: `COMMIT`; tables listed in `supabase_realtime`.
- [ ] **Step 4: Owner clicks Push origin in GitHub Desktop.** Wait for `https://pro-test-dev.vercel.app/` to serve the new `index.html`.
- [ ] **Step 5: Live smoke check (read-only):** a stranger and a report-link viewer get no rows from `test_case_messages`; the site loads with no console errors.
