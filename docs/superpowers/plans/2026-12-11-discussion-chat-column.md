# Discussion Chat Column Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Show each test's discussion as a full-height chat column (wide screens) or slide-out panel (smaller screens and phones), and pop up new messages from other tests, with an on/off switch in Options.

**Architecture:** One `DiscussionThread` instance per portal lives in a new `ChatDock` container. Depending on the screen, the container is either a static column in the portal's row or the existing slide-out panel style, so drafts survive layout changes. Pure decisions live in `discussion-logic.js` with unit tests: which layout, whether to pop up, and the pop-up wording. The UI is verified in the browser against the spare project.

**Tech Stack:** React 18 single file `test-case-collaborator.jsx` (esbuild + Tailwind via `build.mjs`), Supabase realtime, `node:test`.

**Spec:** `docs/superpowers/specs/2026-12-11-discussion-chat-column-design.md` (builds on `2026-12-10-discussion-thread-design.md`).

## Global Constraints

- No database changes. Messages, rules, edit/delete, status lines, @pings, list badges and export behave as today.
- Column at `min-width: 1400px`, width `340px`. Below 1400px, and on phones: slide-out panel.
- The right-hand icon rail (`TesterSampleFilesBar`, 44px, root has `sm:pr-11`) stays. The column sits left of it.
- Pop-up copy: single `"<Name> on <T-id>: <snippet>"`, several `"<n> new messages on <T-4, T-7>"`, plus an **Open** button. It disappears after about 6 seconds.
- Options switch label: **"Pop-up for new messages"**, on by default, stored per browser (localStorage `uat-pro-discussion-popups`, value `"off"` = off).
- "Hide" choice stored per browser (localStorage `uat-pro-chat-hidden`, `"1"` = hidden).
- Never commit an `index.html` built against the spare project. Test builds: `APP_SUPABASE_URL`/`APP_SUPABASE_KEY` → scratchpad `site/`, then `git checkout index.html`.

## Review Focus

- **Window resized across 1400px while typing:** the draft and any open edit survive, because there is one thread instance. Test: Task 2, step 5 (manual).
- **Long thread:** it opens at the newest message. If the reader has scrolled up, a new message does not yank them down. Test: Task 2, step 5 (manual).
- **Panel closed on a smaller screen and a message arrives on the current test:** the message pops up and the test-list badge counts it. It becomes read only when the panel is opened. Tests: Task 1 `shouldPopup` (current test, chat hidden) and Task 3, step 6 (manual).
- **Burst of messages:** they make one grouped pop-up, not a stack. Test: Task 1 `popupText` (several).
- **Pop-ups switched off:** no pop-up appears, but badges and pings still work. Tests: Task 1 `shouldPopup` (disabled) and Task 3, step 6 (manual).

---

### Task 1: Layout and pop-up decisions (pure helpers)

**Files:**
- Modify: `discussion-logic.js`
- Test: `tests/discussion-logic.test.mjs`

**Interfaces:**
- Produces:
  - `chatMode({ phone: boolean, wide: boolean, hidden: boolean }) -> "column" | "panel"`
  - `shouldPopup(msg, { myUserId, currentTestId, chatVisible: boolean, enabled: boolean }) -> boolean`
  - `popupText(items: Array<{ test_case_id, author_name, body }>, labelOf: (testCaseId) => string) -> string`
  - constants `POPUP_PREF_KEY = "uat-pro-discussion-popups"`, `CHAT_HIDDEN_KEY = "uat-pro-chat-hidden"`, `CHAT_MIN_WIDTH = 1400`

- [ ] **Step 1: Write the failing tests**

```js
test('chatMode: column only on wide, non-phone, not hidden', () => {
  assert.equal(chatMode({ phone: false, wide: true, hidden: false }), 'column');
  assert.equal(chatMode({ phone: false, wide: true, hidden: true }), 'panel');
  assert.equal(chatMode({ phone: false, wide: false, hidden: false }), 'panel');
  assert.equal(chatMode({ phone: true, wide: true, hidden: false }), 'panel');
});

test('shouldPopup: only others\' live messages, not the visible thread, and only when enabled', () => {
  const m = { kind: 'message', author_user_id: 'u2', test_case_id: 't4', deleted_at: null };
  const ctx = { myUserId: 'u1', currentTestId: 't1', chatVisible: true, enabled: true };
  assert.equal(shouldPopup(m, ctx), true);
  assert.equal(shouldPopup(m, { ...ctx, enabled: false }), false);
  assert.equal(shouldPopup({ ...m, author_user_id: 'u1' }, ctx), false);
  assert.equal(shouldPopup({ ...m, kind: 'system' }, ctx), false);
  assert.equal(shouldPopup({ ...m, deleted_at: '2026-12-11T00:00:00Z' }, ctx), false);
  assert.equal(shouldPopup({ ...m, test_case_id: 't1' }, ctx), false);                         // in view
  assert.equal(shouldPopup({ ...m, test_case_id: 't1' }, { ...ctx, chatVisible: false }), true); // panel closed
});

test('popupText: one message shows name, test and a short snippet', () => {
  const label = (id) => ({ t4: 'T-4', t7: 'T-7' })[id];
  assert.equal(popupText([{ test_case_id: 't4', author_name: 'Tess', body: 'login\n still   fails' }], label), 'Tess on T-4: login still fails');
  const long = 'x'.repeat(100);
  assert.equal(popupText([{ test_case_id: 't4', author_name: 'Tess', body: long }], label), `Tess on T-4: ${'x'.repeat(60)}…`);
});

test('popupText: several messages are grouped, tests listed once in arrival order', () => {
  const label = (id) => ({ t4: 'T-4', t7: 'T-7' })[id];
  const items = [
    { test_case_id: 't4', author_name: 'Tess', body: 'a' },
    { test_case_id: 't7', author_name: 'Dev', body: 'b' },
    { test_case_id: 't4', author_name: 'Tom', body: 'c' },
  ];
  assert.equal(popupText(items, label), '3 new messages on T-4, T-7');
});
```

- [ ] **Step 2: Run to verify they fail**

Run: `npm test`
Expected: FAIL with "chatMode is not a function" (or a missing export SyntaxError).

- [ ] **Step 3: Implement the four exports in `discussion-logic.js`**

For the snippet, collapse whitespace runs to one space and trim. If the result is longer than 60 characters, keep the first 60 and add `…`.

- [ ] **Step 4: Run to verify they pass**

Run: `npm test`
Expected: all pass (14 tests).

- [ ] **Step 5: Commit**

```bash
git add discussion-logic.js tests/discussion-logic.test.mjs
git commit -m "Add chat layout and pop-up helpers"
```

---

### Task 2: Chat column and slide-out panel

**Files:**
- Modify: `test-case-collaborator.jsx`. The pieces are:
  - `DiscussionThread` (~12558)
  - `TesterTestDetail` and `DevTestDetail` (`discussion` prop, rendered at ~13201 / ~17013)
  - `TesterPortal` (~10685, detail at ~11389, rail at ~11433, phone More sheet at ~11465) and `DevPortal` (~13501, ~14067, ~14103, ~14135)
  - `TesterSampleFilesBar` (~6430, rail buttons ~7012)
  - `PhoneMoreSheet` (~6227)

**Interfaces:**
- Consumes: `chatMode`, `CHAT_HIDDEN_KEY`, `CHAT_MIN_WIDTH` from Task 1. Also the existing `useIsMobile(px)` (true when `innerWidth < px`) and `useDiscussionUnread(...).unread`.
- Produces:
  - `DiscussionThread` new prop `active: boolean` (default `true`). Mark-read runs only while `active`, and again whenever it becomes active.
  - `ChatDock({ mode, open, onClose, onHide, onPin, children })`: `mode` is `"column" | "panel"`, `onHide` is shown in column mode, and `onPin` is shown in panel mode on wide screens only.
  - `TesterSampleFilesBar` new prop `chat = null | { open: boolean, unread: boolean, onToggle: () => void, onClose: () => void }`.
  - `PhoneMoreSheet` new props `onChat = null`, `chatUnread = false`.
  - Per portal: `chatOpen` state and the derived `chatVisible = mode === "column" || chatOpen`, for Task 3.

- [ ] **Step 1: Make `DiscussionThread` fill its container**
  - The header (title + hint) stays at the top.
  - The message list is `flex-1 min-h-0 overflow-y-auto`.
  - The composer is pinned at the bottom (`flex-shrink-0`).
  - **Scrolling:** after the first load and on a test change, scroll to the bottom. When messages change, scroll to the bottom only if the list was within 80px of the bottom before the change.
  - **Marking read:** add the `active` prop and guard the mark-read effect with it.

- [ ] **Step 2: Add `ChatDock` above `TesterTestDetail`**
  - **Column:** `<aside>` with `w-[340px] flex-shrink-0 flex flex-col border-l border-gray-800 bg-gray-900` and full height. Its header has a "Hide" icon button (`PanelRightClose`, title "Hide discussion") that calls `onHide`.
  - **Panel:** reuse the existing side-panel classes from the Read me panel (~6781), with `open` controlling the translate. Its header has a close button, plus "Show as column" (`PanelRightOpen`) when `onPin` is given.
  - Escape closes the panel.

- [ ] **Step 3: Wire the portals**
  - **Detail views:** remove the `discussion` prop from `TesterTestDetail`/`DevTestDetail` and stop rendering it there.
  - **Mode state in each portal:**
    - `wide = !useIsMobile(CHAT_MIN_WIDTH)`
    - `hidden`, from localStorage `CHAT_HIDDEN_KEY`
    - `mode = chatMode({ phone: isPhone, wide, hidden })`
    - `[chatOpen, setChatOpen]`
  - **Placement:** render `<ChatDock>`, wrapping the one `DiscussionThread` with `active={chatVisible}`, as the last child of the row that holds the sidebar and the main column. Render it only when a test is selected and "Other findings" isn't open.
  - **Rail:** pass `chat` to the rail only when `mode === "panel" && !isPhone`, with `unread = (unread[currentTestId] || 0) > 0`. In `TesterSampleFilesBar`, add a Discussion button (`MessageSquare` icon, `RailLabel` "Discussion", red dot when unread) above Options. Opening Pings / Read me / Sample files / About / Options calls `chat.onClose()`, and opening the chat closes those.
  - **Phone:** pass `onChat={() => setChatOpen(true)}` and `chatUnread` to `PhoneMoreSheet`, which adds a "Discussion" tile. Include `chatUnread` in `PhoneTopBar`'s `moreDot`.

- [ ] **Step 4: Run unit tests and build**

Run: `npm test && npm run build`
Expected: all pass, and the output reads "Built index.html".

- [ ] **Step 5: Browser check on the spare project (tester Tess and dev Dev, Rehearsal A)**

Make a spare build, serve it on port 3100, and check:
- **At 1500px:**
  - The column is next to the rail, and the composer stays visible while scrolling the result.
  - A long thread (add 20 messages through the spare DB) opens at the newest message.
  - Scroll up, have another user post: the view doesn't jump.
- **Hide / Show as column:** "Hide" turns it into a rail button plus panel. "Show as column" brings it back. Both survive a reload.
- **Resize to 1200px while typing a draft:** the draft is still there in the panel.
- **Panel closed:** a new message on the current test leaves the list badge counting. Opening the panel clears it.
- **Phone width (390px):** the More sheet shows the Discussion tile, which opens the bottom sheet.
- **Developer portal:** the same, and there are no console errors.

Then run `git checkout index.html`.

- [ ] **Step 6: Commit**

```bash
git add test-case-collaborator.jsx
git commit -m "Show discussion as a chat column on wide screens, slide-out panel elsewhere"
```

---

### Task 3: New-message pop-up and Options switch

**Files:**
- Modify: `test-case-collaborator.jsx` (new hook + toast near `useDiscussionUnread` ~12726; `SettingsModal` ~15591; both portals)

**Interfaces:**
- Consumes: `shouldPopup`, `popupText`, `POPUP_PREF_KEY` (Task 1); `chatVisible`, `setChatOpen`, `mode` per portal (Task 2); the portal's select-test function (`g` in TesterPortal; its equivalent in DevPortal, used by `onOpenPing`).
- Produces:
  - `useDiscussionPopups({ sessionId, currentTestId, chatVisible }) -> { popup: null | { text, testCaseId }, dismiss() }`
  - `DiscussionPopup({ popup, onOpen, onDismiss })`

- [ ] **Step 1: Add the `useDiscussionPopups` hook**
  - Subscribe to INSERTs on `test_case_messages` filtered by `session_id`.
  - For each row, check `shouldPopup` with `myUserId` from `currentUserId()` and `enabled = localStorage[POPUP_PREF_KEY] !== "off"`, read at arrival time.
  - Queue matches. While a pop-up is showing, add new matches to it and restart its 6-second timer.
  - Text: `popupText(queue, labelOf)`, where `labelOf` maps an id to the test's `test_id`. The hook takes `testCases` to build that map.
  - `testCaseId` is the newest queued item's test.
  - Keep `currentTestId` and `chatVisible` in refs so the channel is not re-created when they change.

- [ ] **Step 2: Add the `DiscussionPopup` toast**
  - Position: `fixed z-40 bottom-6 left-1/2 -translate-x-1/2`, `max-w-sm`, in the style of the existing ping toast (~6977). On phones use `bottom-24` so it clears the action bar.
  - Contents: the text, an **Open** button and a ×.
  - **Open:** select that test, and when `mode === "panel"` also `setChatOpen(true)`. Then dismiss.

- [ ] **Step 3: Use both in `TesterPortal` and `DevPortal`**

- [ ] **Step 4: Add the switch to `SettingsModal`**

Add a "Notifications" section after the theme setting. It has a checkbox **"Pop-up for new messages"**, with the hint "A short pop-up when someone writes on another test. Badges and pings stay on." Checked means the stored value is not `"off"`. Toggling writes `"on"` or `"off"`.

- [ ] **Step 5: Run unit tests and build**

Run: `npm test && npm run build`
Expected: all pass, and the output reads "Built index.html".

- [ ] **Step 6: Browser check on the spare project (two browsers: Tess and Dev)**

- **Dev posts on T-2 while Tess views T-1 (wide):** Tess sees "Dev on T-2: …". Open goes to T-2. The toast disappears by itself after about 6 seconds if ignored.
- **Dev posts on T-1 (Tess's current test, column visible):** no pop-up.
- **Tess's own message, and status changes:** no pop-up.
- **Three quick posts on T-2 and one on T-3:** one pop-up, "4 new messages on T-2, T-3".
- **Narrow window, panel closed, Dev posts on T-1:** pop-up appears. Open opens the panel.
- **Options → turn the switch off:** a new post makes no pop-up, but the list badge still appears. Reload: the switch is still off.
- No console errors.

Then run `git checkout index.html`.

- [ ] **Step 7: Commit**

```bash
git add test-case-collaborator.jsx
git commit -m "Pop up new discussion messages from other tests, with an Options switch"
```

---

### Task 4: Release

**Files:**
- Modify: `index.html` (build output)

- [ ] **Step 1:** Run `npm test` and `npm run test:db` (spare env vars). Expected: all pass, with 30 DB tests. The DB tests need 6 anonymous sign-ins and the spare project allows about 30 per hour.
- [ ] **Step 2:** Run `npm run build` with no APP_ vars. Expected: `grep -c badylykbhmujmeaysixg index.html` = 1 and `grep -c jtsrinq index.html` = 0. Then commit `index.html`.
- [ ] **Step 3:** Stop and ask the user before merging to `main`. After the merge, the user clicks **Push origin** in GitHub Desktop. Note: `main` already has the unpushed admin-posting fix (0028156), whose SQL the user applies separately.
- [ ] **Step 4:** Live smoke check: the served `index.html` contains "Pop-up for new messages" and the live database id, and the landing page loads with no console errors.
