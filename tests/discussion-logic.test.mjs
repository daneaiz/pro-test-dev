import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  EDIT_WINDOW_MS, MAX_BODY, systemLineText, canEdit, canDelete, validateBody, unreadMap,
  chatMode, shouldPopup, popupText, popupSpot, POPUP_PREF_KEY, CHAT_HIDDEN_KEY, CHAT_MIN_WIDTH, composerKey, startsGroup,
} from '../discussion-logic.js';

const tester = (body) => ({ author_name: 'Tess', author_role: 'tester', body });
const dev = (body) => ({ author_name: 'Ravi', author_role: 'dev', body });

test('constants', () => {
  assert.equal(EDIT_WINDOW_MS, 300000);
  assert.equal(MAX_BODY, 4000);
});

test('systemLineText words tester results', () => {
  assert.equal(systemLineText(tester('Fail')), 'Tess marked Fail');
  assert.equal(systemLineText(tester('Pass')), 'Tess marked Pass');
  assert.equal(systemLineText(tester('Blocked')), 'Tess marked Blocked');
  assert.equal(systemLineText(tester('Needs Review')), 'Tess marked Needs review');
  assert.equal(systemLineText(tester('Not Tested')), 'Tess cleared the result');
});

test('systemLineText words developer marks', () => {
  assert.equal(systemLineText(dev('in_progress')), 'Ravi started fixing');
  assert.equal(systemLineText(dev('fixed:not_merged')), 'Ravi marked Fixed (not merged yet)');
  assert.equal(systemLineText(dev('fixed:ready')), 'Ravi marked Fixed, ready to re-test');
  assert.equal(systemLineText(dev('cleared')), 'Ravi removed their fix mark');
});

const NOW = Date.parse('2026-12-11T10:00:00Z');
const msg = (over = {}) => ({ kind: 'message', author_user_id: 'me', deleted_at: null, created_at: new Date(NOW - 60000).toISOString(), ...over });

test('canEdit: own message inside 5 minutes only', () => {
  assert.equal(canEdit(msg({ created_at: new Date(NOW - 299000).toISOString() }), 'me', NOW), true);
  assert.equal(canEdit(msg({ created_at: new Date(NOW - 301000).toISOString() }), 'me', NOW), false);
  assert.equal(canEdit(msg(), 'someone-else', NOW), false);
  assert.equal(canEdit(msg({ deleted_at: new Date(NOW).toISOString() }), 'me', NOW), false);
  assert.equal(canEdit(msg({ kind: 'system' }), 'me', NOW), false);
});

test('canDelete: own message at any age', () => {
  assert.equal(canDelete(msg({ created_at: '2020-01-01T00:00:00Z' }), 'me'), true);
  assert.equal(canDelete(msg(), 'someone-else'), false);
  assert.equal(canDelete(msg({ deleted_at: '2026-12-11T09:00:00Z' }), 'me'), false);
  assert.equal(canDelete(msg({ kind: 'system' }), 'me'), false);
});

test('validateBody', () => {
  assert.equal(validateBody('   \n '), 'Write a message first.');
  assert.equal(validateBody('x'.repeat(4001)), 'Keep it under 4,000 characters.');
  assert.equal(validateBody('x'.repeat(4000)), null);
  assert.equal(validateBody('ok'), null);
});

test('unreadMap', () => {
  assert.deepEqual(unreadMap([{ test_case_id: 'a', unread: 2 }, { test_case_id: 'b', unread: 1 }]), { a: 2, b: 1 });
  assert.deepEqual(unreadMap(null), {});
});

test('mentions in discussion use sendPings field "Discussion": newlyMentioned finds @Tess once', async () => {
  const { newlyMentioned, mentionCount } = await import('../discussion-logic.js');
  assert.deepEqual(newlyMentioned('', "@Tess's notes", ['Tess', 'Tom']), ['Tess']);
  assert.deepEqual(newlyMentioned('', '@Sam', ['Samantha']), []); // half-typed name pings nobody
  assert.equal(mentionCount('hi @Tess and @tess again ', 'Tess'), 2);
  assert.deepEqual(newlyMentioned('@Tess hi', '@Tess hi, @Tess ', ['Tess']), ['Tess']);
});

test('discussionExportLines: oldest first, deleted left out, system lines plain', async () => {
  const { discussionExportLines } = await import('../discussion-logic.js');
  const rows = [
    { kind: 'message', author_name: 'Dev', author_role: 'dev', body: 'On it', created_at: '2026-12-11T10:05:00Z' },
    { kind: 'message', author_name: 'Tess', author_role: 'tester', body: 'Broken\non Safari', created_at: '2026-12-11T10:00:00Z' },
    { kind: 'message', author_name: 'Tom', author_role: 'tester', body: '', deleted_at: '2026-12-11T10:06:00Z', created_at: '2026-12-11T10:04:00Z' },
    { kind: 'system', author_name: 'Dev', author_role: 'dev', body: 'fixed:ready', created_at: '2026-12-11T10:10:00Z' },
  ];
  const fmt = (iso) => iso.slice(11, 16);
  assert.deepEqual(discussionExportLines(rows, fmt), [
    'Tess (Tester), 10:00: Broken\non Safari',
    'Dev (Developer), 10:05: On it',
    'Dev marked Fixed, ready to re-test (10:10)',
  ]);
  assert.deepEqual(discussionExportLines([], fmt), []);
});

test('chat constants', () => {
  assert.equal(POPUP_PREF_KEY, 'uat-pro-discussion-popups');
  assert.equal(CHAT_HIDDEN_KEY, 'uat-pro-chat-hidden');
  assert.equal(CHAT_MIN_WIDTH, 1400);
});

test('chatMode: column only on wide, non-phone, not hidden', () => {
  assert.equal(chatMode({ phone: false, wide: true, hidden: false }), 'column');
  assert.equal(chatMode({ phone: false, wide: true, hidden: true }), 'panel');
  assert.equal(chatMode({ phone: false, wide: false, hidden: false }), 'panel');
  assert.equal(chatMode({ phone: true, wide: true, hidden: false }), 'panel');
});

test("shouldPopup: only others' live messages, not the visible thread, and only when enabled", () => {
  const m = { kind: 'message', author_user_id: 'u2', test_case_id: 't4', deleted_at: null };
  const ctx = { myUserId: 'u1', currentTestId: 't1', chatVisible: true, enabled: true };
  assert.equal(shouldPopup(m, ctx), true);
  assert.equal(shouldPopup(m, { ...ctx, enabled: false }), false);
  assert.equal(shouldPopup({ ...m, author_user_id: 'u1' }, ctx), false);
  assert.equal(shouldPopup({ ...m, kind: 'system' }, ctx), false);
  assert.equal(shouldPopup({ ...m, deleted_at: '2026-12-11T00:00:00Z' }, ctx), false);
  assert.equal(shouldPopup({ ...m, test_case_id: 't1' }, ctx), false);
  assert.equal(shouldPopup({ ...m, test_case_id: 't1' }, { ...ctx, chatVisible: false }), true);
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

test('popupSpot: keeps the pop-up clear of an open chat panel or sheet', () => {
  assert.equal(popupSpot({ mode: 'column', open: false, phone: false }), 'center');
  assert.equal(popupSpot({ mode: 'panel', open: false, phone: false }), 'center');
  assert.equal(popupSpot({ mode: 'panel', open: true, phone: false }), 'left');
  assert.equal(popupSpot({ mode: 'panel', open: false, phone: true }), 'center');
  assert.equal(popupSpot({ mode: 'panel', open: true, phone: true }), 'top');
});

test('composerKey: Enter sends, Cmd/Ctrl/Shift+Enter is a new line, phones keep Enter as a new line', () => {
  const k = (o) => composerKey({ key: 'Enter', meta: false, ctrl: false, shift: false, composing: false, touch: false, ...o });
  assert.equal(k({}), 'send');
  assert.equal(k({ meta: true }), 'newline');
  assert.equal(k({ ctrl: true }), 'newline');
  assert.equal(k({ shift: true }), 'newline');
  assert.equal(k({ composing: true }), null);
  assert.equal(k({ touch: true }), null);
  assert.equal(k({ key: 'a' }), null);
});

test('startsGroup: same person within 5 minutes stacks under one name line', () => {
  const msg = (name, role, at, kind = 'message') => ({ kind, author_name: name, author_role: role, created_at: new Date(Date.UTC(2026, 0, 1, 10, at)).toISOString() });
  assert.equal(startsGroup(null, msg('Tess', 'tester', 0)), true);
  assert.equal(startsGroup(msg('Tess', 'tester', 0), msg('Tess', 'tester', 4)), false);
  assert.equal(startsGroup(msg('Tess', 'tester', 0), msg('Tess', 'tester', 6)), true); // too long apart
  assert.equal(startsGroup(msg('Tess', 'tester', 0), msg('Dev', 'dev', 1)), true); // someone else
  assert.equal(startsGroup(msg('Sam', 'tester', 0), msg('Sam', 'dev', 1)), true); // same name, other role
  assert.equal(startsGroup(msg('Tess', 'tester', 0, 'system'), msg('Tess', 'tester', 1)), true); // after a status line
});

test('composerKey: Enter while picking a character in a Japanese/Chinese keyboard (Safari keyCode 229) does not send', () => {
  assert.equal(composerKey({ key: 'Enter', meta: false, ctrl: false, shift: false, composing: false, touch: false, keyCode: 229 }), null);
  assert.equal(composerKey({ key: 'Enter', meta: false, ctrl: false, shift: false, composing: false, touch: false, keyCode: 13 }), 'send');
});
