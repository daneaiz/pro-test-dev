# Profile Emoji Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Each person in a session gets an emoji "profile picture" (picked in Options, or a name-based default) shown in a tinted circle beside their name in discussions, the sidebar footer, the @mention picker and the Pings list.

**Architecture:** Pure helpers (emoji sets, default-by-name, lookup) in a new `profile-emoji.js`, unit-tested. A new Supabase table `profile_emojis` holds picks; one hook in the app loads and live-updates them per session and exposes them through a React context next to the existing `PeopleContext`. One small `Avatar` component renders the circle everywhere.

**Tech Stack:** React 18 single-file app (`test-case-collaborator.jsx`), esbuild via `build.mjs`, Tailwind, Supabase (Postgres + RLS + realtime), `node --test`.

**Spec:** `docs/superpowers/specs/2026-12-13-profile-emoji-design.md`

## Global Constraints

- Sets: Food, Sports, Tech, 20 emojis each.
- Default: no pick means an emoji derived from the name; same name gives same emoji for everyone. Nothing stored until someone picks.
- Shown only in: discussion messages (beside author name), own name in sidebar footer, @mention picker rows, Pings list (beside sender). Not tester tabs.
- Look: emoji in a circle with soft tint background. ~20px in footer, mention picker, pings; ~24px beside discussion names. Neutral tint (`bg-gray-800`); developers get the developer tint (`bg-dev-500/15`).
- Options section title: "Profile emoji", with a "Surprise me" button. Picking saves immediately.
- Names matched case-insensitively.
- Roles in data: `'tester'` | `'dev'` (same as `test_case_messages.author_role`).
- No em dashes in app copy.
- Never commit an `index.html` built against the spare project. Never commit DB passwords or connection strings.
- No "Co-Authored-By" lines in commits.

## Review Focus

1. Table missing (live DB before SQL pasted): app must still show default emojis and Options must say saving isn't set up yet, not crash. Test: `emojiFor` with empty picks returns default (Task 1); manual check with spare before SQL applied (Task 3).
2. Name with different case or extra spaces ("tess " vs "Tess"): same emoji. Test in Task 1.
3. Empty/missing name: `defaultEmoji("")` returns a valid emoji, no throw. Test in Task 1.
4. Person who is both tester and developer, looked up without role (mention picker): tester pick wins, then dev pick, then default. Test in Task 1.
5. Another person's pick arriving over realtime updates their avatar without refresh. Manual check in Task 4 with two browsers.

---

### Task 1: Pure helpers

**Files:**
- Create: `profile-emoji.js`
- Test: `tests/profile-emoji.test.mjs`

**Interfaces:**
- Produces:
  - `EMOJI_SETS: { Food: string[], Sports: string[], Tech: string[] }` (20 each, no duplicates across sets)
  - `ALL_EMOJIS: string[]` (all 60, in set order)
  - `nameKey(name: string): string` (trimmed, lower-cased)
  - `pickKey(role: 'tester'|'dev', name: string): string` returns `` `${role}:${nameKey(name)}` ``
  - `defaultEmoji(name: string): string` (stable hash of `nameKey(name)` into `ALL_EMOJIS`)
  - `emojiFor(picks: Record<string,string>, name: string, role?: 'tester'|'dev'|null): string`
  - `randomEmoji(current?: string): string` (any of `ALL_EMOJIS` except `current`)

- [ ] **Step 1: Write failing tests**

```js
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { EMOJI_SETS, ALL_EMOJIS, pickKey, defaultEmoji, emojiFor, randomEmoji } from '../profile-emoji.js';

test('three sets of 20, no duplicates', () => {
  assert.deepEqual(Object.keys(EMOJI_SETS), ['Food', 'Sports', 'Tech']);
  for (const k in EMOJI_SETS) assert.equal(EMOJI_SETS[k].length, 20);
  assert.equal(new Set(ALL_EMOJIS).size, 60);
});
test('default is stable and ignores case and spaces', () => {
  assert.equal(defaultEmoji('Tess'), defaultEmoji(' tess '));
  assert.ok(ALL_EMOJIS.includes(defaultEmoji('Tess')));
});
test('default handles empty name', () => {
  assert.ok(ALL_EMOJIS.includes(defaultEmoji('')));
  assert.ok(ALL_EMOJIS.includes(defaultEmoji(undefined)));
});
test('defaults spread across names', () => {
  const names = ['Tess', 'Newbie', 'Dev', 'Vicky', 'Sam', 'Ali', 'Mei', 'Raj', 'Jo', 'Kim'];
  assert.ok(new Set(names.map(defaultEmoji)).size >= 6);
});
test('stored pick wins for that role, case-insensitive', () => {
  const picks = { [pickKey('dev', 'Tess')]: '🍕' };
  assert.equal(emojiFor(picks, 'TESS', 'dev'), '🍕');
  assert.equal(emojiFor(picks, 'Tess', 'tester'), defaultEmoji('Tess'));
});
test('no role: tester pick, then dev pick, then default', () => {
  assert.equal(emojiFor({ 'tester:sam': '⚽', 'dev:sam': '💻' }, 'Sam'), '⚽');
  assert.equal(emojiFor({ 'dev:sam': '💻' }, 'Sam'), '💻');
  assert.equal(emojiFor({}, 'Sam'), defaultEmoji('Sam'));
});
test('randomEmoji never repeats current', () => {
  for (let i = 0; i < 200; i++) assert.notEqual(randomEmoji('🍕'), '🍕');
});
```

- [ ] **Step 2: Run, expect fail**

Run: `npm test`
Expected: FAIL, cannot find module `../profile-emoji.js`.

- [ ] **Step 3: Implement `profile-emoji.js`** as an ES module (same style as `link-logic.js`). Pick single-codepoint-looking, widely supported emojis (no flags, no skin-tone or ZWJ sequences). Hash: simple 32-bit string hash (e.g. `h = (h * 31 + charCode) >>> 0`) mod 60.

- [ ] **Step 4: Run, expect pass**

Run: `npm test`
Expected: all tests pass (23 old + 7 new = 30).

- [ ] **Step 5: Commit**

```bash
git add profile-emoji.js tests/profile-emoji.test.mjs
git commit -m "Profile emoji: emoji sets and name-based default"
```

### Task 2: Database table SQL

**Files:**
- Create: `profile-emojis.sql`

**Interfaces:**
- Produces: table `public.profile_emojis(session_id uuid references sessions(id) on delete cascade, role text check (role in ('tester','dev')), name_key text, emoji text check (char_length(emoji) between 1 and 16), updated_at timestamptz default now(), primary key (session_id, role, name_key))`.

- [ ] **Step 1: Write the SQL** (idempotent, like `discussion-threads.sql`):
  - `create table if not exists ...` as above.
  - `alter table ... enable row level security;`, grant select/insert/update to `authenticated`.
  - Select policy: `public.has_session_role(session_id, 'any') or public.is_admin()`.
  - Insert and update policies: `public.has_session_role(session_id, role) or public.is_admin()`.
  - Add to `supabase_realtime` publication guarded by `pg_publication_tables` check (copy the pattern at `discussion-threads.sql:275`).
  - Header comment says: paste into Supabase SQL Editor; safe to run twice.

- [ ] **Step 2: Apply to spare project.** Spare DB connection string was lost, so ask the user to paste `profile-emojis.sql` into the spare project's SQL Editor (spare = `jtsrinqalhssefdozzdn`). Expected: "Success. No rows returned".

- [ ] **Step 3: Verify rules on spare** with a throwaway node script in the scratchpad (not committed), using anonymous sign-in like `tests/db/discussion-db.test.mjs` and session "Rehearsal A" (tester code 4321, dev code 8765):
  - signed-in browser with no seat: select returns 0 rows, upsert fails.
  - tester seat: upsert `role='tester', name_key='tess'` succeeds; upsert `role='dev'` fails.
  - dev seat: can read the tester row.
  Expected: all three as stated.

- [ ] **Step 4: Commit**

```bash
git add profile-emojis.sql
git commit -m "Profile emoji: database table and access rules"
```

### Task 3: Load picks, Avatar, Options picker

**Files:**
- Modify: `test-case-collaborator.jsx` (imports near line 29; contexts near line 422; both `PeopleContext.Provider` sites at ~11409 and ~14345; `SettingsModal` ~16044, insert section before `<ThemeSetting />` ~16113)

**Interfaces:**
- Consumes: Task 1 exports; Task 2 table.
- Produces:
  - `ProfileEmojiContext` value `{ picks: Record<string,string>, ready: boolean, missing: boolean, save: (role, name, emoji) => Promise<boolean> }`
  - `useProfileEmojis(sessionId): ProfileEmojiContext value` (loads rows for session, builds `picks` keyed by `pickKey(row.role, row.name_key)`, subscribes to realtime on `profile_emojis` with `filter: session_id=eq.<id>`, `missing=true` when the table doesn't exist; `save` upserts and updates `picks` optimistically)
  - `Avatar({ name, role = null, size = 20 })`: `<span>` circle, `w/h` = size px, `rounded-full`, centred emoji at ~60% of size, `bg-dev-500/15` when `role === 'dev'` else `bg-gray-800`, `aria-hidden`, `flex-shrink-0`.
  - `ProfileEmojiSetting({ myName, myRole })`: shows current emoji large (Avatar size 40), "Surprise me" button (`randomEmoji(current)` then save), and three labelled grids (Food, Sports, Tech), current pick outlined. When `missing`, one gray line: "Saving emojis isn't set up for this session yet." and buttons disabled.

- [ ] **Step 1:** Add imports, context, hook and `Avatar`. Wrap each portal's `PeopleContext.Provider` children with `<ProfileEmojiContext.Provider value={useProfileEmojis(sessionId)}>` (call the hook at the top of `TesterPortal` / `DevPortal`, not inline in JSX).
- [ ] **Step 2:** Add `ProfileEmojiSetting` and render it first in `SettingsModal`'s body, followed by a divider. SettingsModal's `roleLabel` prop is "Tester"/"Developer": map to `'tester'`/`'dev'`.
- [ ] **Step 3:** `npm test` (expect 30 pass) and `npm run build` (expect no errors).
- [ ] **Step 4:** Spare build check (procedure: build with `APP_SUPABASE_URL`/`APP_SUPABASE_KEY` for spare, copy to scratchpad `site/index.html`, `git checkout index.html`). In browser at `http://127.0.0.1:3100/?session=11111111-1111-1111-1111-111111111111` as Tess: Options shows Profile emoji; pick 🍕; reload; still 🍕. Expected: as stated, no console errors.
- [ ] **Step 5: Commit** (live build only; verify `badylykbhmujmeaysixg` count 1, `jtsrinqalhssefdozzdn` count 0 in `index.html`)

```bash
git add test-case-collaborator.jsx index.html
git commit -m "Profile emoji: pick yours in Options"
```

### Task 4: Show avatars in the four places

**Files:**
- Modify: `test-case-collaborator.jsx`: `SidebarFooter` (~11949, before the name span; role "Tester"/"Developer" maps to tester/dev), `DiscussionThread` header row (~12876, before author name, size 24, role `m.author_role`; continuation messages in a group get no avatar but keep alignment by indenting body under the name, i.e. left padding equal to avatar width + gap), `MentionTextarea` people rows (~645 onwards, size 20, role null), Pings list (~7010, size 20, role `pg.from_role`).

**Interfaces:**
- Consumes: `Avatar`, `ProfileEmojiContext` from Task 3.

- [ ] **Step 1:** Add `Avatar` in each spot. Discussion header row switches to `items-center` so the circle lines up with the name.
- [ ] **Step 2:** `npm test` (30 pass) and `npm run build`.
- [ ] **Step 3:** Spare build check, two browsers (Tess as tester, Dev as developer) on T-1: both see each other's avatar in discussion; Dev changes emoji in Options and Tess's view updates without refresh; @ picker shows avatars; ping Tess from Dev and Tess's Pings list shows Dev's avatar with developer tint; footer shows own avatar. Tester tabs unchanged. Screenshot at 320px chat column for the user.
- [ ] **Step 4: Commit** (live build, same URL check as Task 3)

```bash
git add test-case-collaborator.jsx index.html
git commit -m "Profile emoji: show beside names in chat, footer, mentions and pings"
```

### Task 5: Hand-off

- [ ] Give the user `profile-emojis.sql` to paste into the live Supabase SQL Editor, then ask before pushing (user clicks Push origin in GitHub Desktop). After push: fetch pro-test-dev.vercel.app, compare with local `index.html`, check no console errors.
