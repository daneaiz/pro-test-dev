// Database rules for discussion threads, run against the spare (rehearsal) Supabase project.
// Needs: SPARE_URL, SPARE_KEY (publishable key), SPARE_DB_URL (session-pooler connection string).
// The spare project must have security-upgrade.sql and discussion-threads.sql applied,
// anonymous sign-ins on, and admin code 1234.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { createClient } from '@supabase/supabase-js';
import pg from 'pg';

const { SPARE_URL, SPARE_KEY, SPARE_DB_URL } = process.env;
if (!SPARE_URL || !SPARE_KEY || !SPARE_DB_URL) throw new Error('Set SPARE_URL, SPARE_KEY and SPARE_DB_URL');

const memoryStorage = () => {
  const m = new Map();
  return { getItem: (k) => m.get(k) ?? null, setItem: (k, v) => m.set(k, v), removeItem: (k) => m.delete(k) };
};
const signedIn = async () => {
  const c = createClient(SPARE_URL, SPARE_KEY, { auth: { storage: memoryStorage(), autoRefreshToken: false } });
  const { error } = await c.auth.signInAnonymously();
  if (error) throw error;
  return c;
};
const uid = async (c) => (await c.auth.getUser()).data.user.id;

const sid = crypto.randomUUID();
const tc1 = crypto.randomUUID(), tc2 = crypto.randomUUID(), tc3 = crypto.randomUUID(), tc4 = crypto.randomUUID();
const tc5 = crypto.randomUUID(), tc6 = crypto.randomUUID();
const OTHER_SESSION_TEST = 'aaaaaaaa-0000-0000-0000-000000000001'; // "Rehearsal A" on the spare project
const reportKey = 'rk-' + crypto.randomUUID();
let db, admin, tess, tom, dev, viewer, stranger;

const post = (c, fields) =>
  c.from('test_case_messages')
    .insert({ session_id: sid, test_case_id: tc1, author_name: 'Tess', author_role: 'tester', body: 'hello', ...fields })
    .select()
    .single();
const systemLines = async (testCaseId) =>
  (await db.query(`select * from test_case_messages where test_case_id = $1 and kind = 'system' order by created_at`, [testCaseId])).rows;
const unreadFor = async (c, name, role) => {
  const { data, error } = await c.rpc('discussion_unread', { sid, reader: name, reader_role: role });
  if (error) throw error;
  return Object.fromEntries(data.map((r) => [r.test_case_id, r.unread]));
};

before(async () => {
  db = new pg.Client({ connectionString: SPARE_DB_URL, ssl: { rejectUnauthorized: false } });
  await db.connect();
  admin = await signedIn();
  assert.equal((await admin.rpc('check_admin_code', { code: '1234' })).data, true);
  let r = await admin.from('sessions').insert({ id: sid, name: 'Discussion test', testers: ['Tess', 'Tom'], developers: ['Dev'] });
  assert.ifError(r.error);
  r = await admin.from('session_secrets').upsert({ session_id: sid, tester_code: '1357', developer_code: '2468', report_key: reportKey });
  assert.ifError(r.error);
  r = await admin.from('test_cases').insert([tc1, tc2, tc3, tc4, tc5, tc6].map((id, i) => ({ id, session_id: sid, position: i + 1, title: `T${i + 1}` })));
  assert.ifError(r.error);
  [tess, tom, dev, viewer, stranger] = await Promise.all([signedIn(), signedIn(), signedIn(), signedIn(), signedIn()]);
  assert.equal((await tess.rpc('join_session', { sid, as_role: 'tester', code: '1357' })).data, true);
  assert.equal((await tom.rpc('join_session', { sid, as_role: 'tester', code: '1357' })).data, true);
  assert.equal((await dev.rpc('join_session', { sid, as_role: 'dev', code: '2468' })).data, true);
  assert.equal((await viewer.rpc('join_report', { sid, key: reportKey })).data, true);
});

after(async () => {
  await admin?.from('sessions').delete().eq('id', sid);
  await db?.end();
});

// ── Who can read and post ───────────────────────────────────────────────────

test('tester and developer can post and read', async () => {
  const a = await post(tess, { body: 'from Tess' });
  assert.ifError(a.error);
  assert.equal(a.data.author_user_id, await uid(tess));
  const b = await post(dev, { author_name: 'Dev', author_role: 'dev', body: 'from Dev' });
  assert.ifError(b.error);
  const read = await tess.from('test_case_messages').select('body').eq('test_case_id', tc1);
  assert.deepEqual(read.data.map((m) => m.body).sort(), ['from Dev', 'from Tess']);
});

test('admin can read', async () => {
  const r = await admin.from('test_case_messages').select('id').eq('session_id', sid);
  assert.ok(r.data.length >= 2);
});

test('report viewer cannot read messages', async () => {
  const r = await viewer.from('test_case_messages').select('id').eq('session_id', sid);
  assert.equal(r.data.length, 0);
  const u = await viewer.rpc('discussion_unread', { sid, reader: 'x', reader_role: 'tester' });
  assert.ok(u.error || u.data.length === 0);
  const p = await post(viewer, { body: 'viewer post' });
  assert.ok(p.error);
});

test('stranger cannot read messages', async () => {
  const r = await stranger.from('test_case_messages').select('id').eq('session_id', sid);
  assert.equal(r.data.length, 0);
  const p = await post(stranger, { body: 'stranger post' });
  assert.ok(p.error);
});

test('admin can post from a tester screen without joining as tester', async () => {
  const r = await post(admin, { test_case_id: tc1, author_name: 'Tess', body: 'admin posting as tester' });
  assert.ifError(r.error);
  assert.equal(r.data.author_user_id, await uid(admin));
});

test('blank message is refused', async () => {
  assert.ok((await post(tess, { body: '   \n ' })).error);
});

test('message over 4000 characters is refused', async () => {
  assert.ok((await post(tess, { body: 'x'.repeat(4001) })).error);
  assert.ifError((await post(tess, { body: 'x'.repeat(4000) })).error);
});

test('cannot post as system', async () => {
  assert.ok((await post(tess, { kind: 'system', body: 'Fail' })).error);
});

test("cannot post with someone else's user id", async () => {
  assert.ok((await post(tess, { author_user_id: await uid(dev) })).error);
});

test('cannot post to a test case of another session', async () => {
  assert.ok((await post(tess, { test_case_id: OTHER_SESSION_TEST })).error);
});

// ── Edit and delete ─────────────────────────────────────────────────────────

test('author can edit within 5 minutes and edited_at is set', async () => {
  const { data: m } = await post(tess, { body: 'first' });
  const r = await tess.rpc('discussion_edit', { msg_id: m.id, new_body: 'second' });
  assert.ifError(r.error);
  const row = (await db.query('select body, edited_at from test_case_messages where id = $1', [m.id])).rows[0];
  assert.equal(row.body, 'second');
  assert.ok(row.edited_at);
});

test('author cannot edit after 5 minutes', async () => {
  const { data: m } = await post(tess, { body: 'old' });
  await db.query(`update test_case_messages set created_at = now() - interval '6 minutes' where id = $1`, [m.id]);
  const r = await tess.rpc('discussion_edit', { msg_id: m.id, new_body: 'too late' });
  assert.match(r.error?.message || '', /5 minutes/);
});

test('another user cannot edit or delete', async () => {
  const { data: m } = await post(tess, { body: 'mine' });
  assert.match((await tom.rpc('discussion_edit', { msg_id: m.id, new_body: 'hijack' })).error?.message || '', /your own/);
  assert.match((await tom.rpc('discussion_delete', { msg_id: m.id })).error?.message || '', /your own/);
});

test("admin cannot delete someone else's message", async () => {
  const { data: m } = await post(tess, { body: 'keep' });
  assert.ok((await admin.rpc('discussion_delete', { msg_id: m.id })).error);
  const row = (await db.query('select deleted_at from test_case_messages where id = $1', [m.id])).rows[0];
  assert.equal(row.deleted_at, null);
});

test('author can delete after 5 minutes; body cleared, deleted_at set', async () => {
  const { data: m } = await post(tess, { body: 'delete me' });
  await db.query(`update test_case_messages set created_at = now() - interval '1 day' where id = $1`, [m.id]);
  assert.ifError((await tess.rpc('discussion_delete', { msg_id: m.id })).error);
  const row = (await db.query('select body, deleted_at from test_case_messages where id = $1', [m.id])).rows[0];
  assert.equal(row.body, '');
  assert.ok(row.deleted_at);
});

test('deleted message cannot be edited', async () => {
  const { data: m } = await post(tess, { body: 'gone soon' });
  await tess.rpc('discussion_delete', { msg_id: m.id });
  assert.match((await tess.rpc('discussion_edit', { msg_id: m.id, new_body: 'back' })).error?.message || '', /deleted/);
});

// ── Status lines ────────────────────────────────────────────────────────────

test('tester status change writes one system line "Fail" about Tess', async () => {
  const r = await tess.from('findings').upsert({ test_case_id: tc1, session_id: sid, tester_name: 'Tess', status: 'Fail' });
  assert.ifError(r.error);
  const lines = await systemLines(tc1);
  assert.equal(lines.length, 1);
  assert.equal(lines[0].body, 'Fail');
  assert.equal(lines[0].author_name, 'Tess');
  assert.equal(lines[0].author_role, 'tester');
  assert.equal(lines[0].about_tester, 'Tess');
});

test('two status changes within 2 minutes leave one line with the latest status', async () => {
  await tess.from('findings').upsert({ test_case_id: tc2, session_id: sid, tester_name: 'Tess', status: 'Pass' });
  await tess.from('findings').upsert({ test_case_id: tc2, session_id: sid, tester_name: 'Tess', status: 'Blocked' });
  const lines = await systemLines(tc2);
  assert.equal(lines.length, 1);
  assert.equal(lines[0].body, 'Blocked');
});

test('admin-only change to findings writes no system line', async () => {
  const r = await admin.from('findings').update({ status: 'Pass' }).eq('test_case_id', tc1).eq('tester_name', 'Tess');
  assert.ifError(r.error);
  const lines = await systemLines(tc1);
  assert.equal(lines.length, 1);
  assert.equal(lines[0].body, 'Fail');
});

test('saving notes without changing status writes no system line', async () => {
  await db.query(`update test_case_messages set created_at = now() - interval '10 minutes' where test_case_id = $1 and kind = 'system'`, [tc1]);
  const r = await tess.from('findings').update({ notes: 'more detail' }).eq('test_case_id', tc1).eq('tester_name', 'Tess');
  assert.ifError(r.error);
  assert.equal((await systemLines(tc1)).length, 1);
});

test('first save with status Not Tested writes no system line', async () => {
  const r = await tom.from('findings').upsert({ test_case_id: tc4, session_id: sid, tester_name: 'Tom', status: 'Not Tested', notes: 'started' });
  assert.ifError(r.error);
  assert.equal((await systemLines(tc4)).length, 0);
});

test('developer marking ready to retest writes "fixed:ready"; unmarking writes "cleared"', async () => {
  let r = await dev.from('done_marks').upsert({ test_case_id: tc1, session_id: sid, developer_name: 'Dev', status: 'fixed', fix_stage: null });
  assert.ifError(r.error);
  let devLines = (await systemLines(tc1)).filter((l) => l.author_name === 'Dev');
  assert.equal(devLines.length, 1);
  assert.equal(devLines[0].body, 'fixed:ready');
  assert.equal(devLines[0].author_role, 'dev');
  r = await dev.from('done_marks').delete().eq('test_case_id', tc1).eq('developer_name', 'Dev');
  assert.ifError(r.error);
  devLines = (await systemLines(tc1)).filter((l) => l.author_name === 'Dev');
  assert.equal(devLines.at(-1).body, 'cleared');
});

test('nobody can write status lines directly', async () => {
  const args = { sid, tcid: tc5, who: 'Fake', who_role: 'dev', about: null, what: 'fixed:ready' };
  for (const c of [tess, viewer, stranger]) {
    const { error } = await c.rpc('discussion_status_line', args);
    assert.ok(error, 'expected the call to be refused');
  }
  assert.equal((await systemLines(tc5)).length, 0);
});

test('developer removing a note-only row writes no status line', async () => {
  let r = await dev.from('done_marks').upsert({ test_case_id: tc5, session_id: sid, developer_name: 'Dev', status: null, note: 'looking' });
  assert.ifError(r.error);
  r = await dev.from('done_marks').delete().eq('test_case_id', tc5).eq('developer_name', 'Dev');
  assert.ifError(r.error);
  assert.equal((await systemLines(tc5)).length, 0);
});

test('developer clearing their mark but keeping a note writes "cleared"', async () => {
  let r = await dev.from('done_marks').upsert({ test_case_id: tc6, session_id: sid, developer_name: 'Dev', status: 'in_progress', note: 'on it' });
  assert.ifError(r.error);
  r = await dev.from('done_marks').upsert({ test_case_id: tc6, session_id: sid, developer_name: 'Dev', status: null, note: 'on it' });
  assert.ifError(r.error);
  const lines = await systemLines(tc6);
  assert.equal(lines.length, 1);
  assert.equal(lines[0].body, 'cleared');
});

// ── Unread ──────────────────────────────────────────────────────────────────

test("unread counts only others' messages since last read", async () => {
  await post(tess, { test_case_id: tc3, body: 'Tess on T3' });
  await post(dev, { test_case_id: tc3, author_name: 'Dev', author_role: 'dev', body: 'Dev 1' });
  await post(dev, { test_case_id: tc3, author_name: 'Dev', author_role: 'dev', body: 'Dev 2' });
  assert.equal((await unreadFor(tess, 'Tess', 'tester'))[tc3], 2);
  assert.equal((await unreadFor(dev, 'Dev', 'dev'))[tc3], 1);
});

test('system lines and deleted messages are not unread', async () => {
  const { data: m } = await post(dev, { test_case_id: tc3, author_name: 'Dev', author_role: 'dev', body: 'Dev 3, deleted' });
  await dev.rpc('discussion_delete', { msg_id: m.id });
  await tom.from('findings').upsert({ test_case_id: tc3, session_id: sid, tester_name: 'Tom', status: 'Fail' });
  assert.equal((await systemLines(tc3)).length, 1);
  assert.equal((await unreadFor(tess, 'Tess', 'tester'))[tc3], 2);
});

test('mark_read resets the count to 0', async () => {
  assert.ifError((await tess.rpc('discussion_mark_read', { sid, tcid: tc3, reader: 'Tess', reader_role: 'tester' })).error);
  assert.equal((await unreadFor(tess, 'Tess', 'tester'))[tc3], undefined);
  await new Promise((r) => setTimeout(r, 50));
  await post(dev, { test_case_id: tc3, author_name: 'Dev', author_role: 'dev', body: 'Dev 4' });
  assert.equal((await unreadFor(tess, 'Tess', 'tester'))[tc3], 1);
});

test('reader name matching ignores capitals', async () => {
  assert.equal((await unreadFor(dev, 'DEV', 'dev'))[tc3], 1); // Tess's message only; Dev's own excluded
  await dev.rpc('discussion_mark_read', { sid, tcid: tc3, reader: 'dev', reader_role: 'dev' });
  assert.equal((await unreadFor(dev, 'Dev', 'dev'))[tc3], undefined);
});

test('before first read, only messages after discussion_launched_at count', async () => {
  const { data: old } = await post(dev, { test_case_id: tc4, author_name: 'Dev', author_role: 'dev', body: 'before launch' });
  await db.query(
    `update test_case_messages set created_at = (select value::timestamptz from app_settings where key = 'discussion_launched_at') - interval '1 day' where id = $1`,
    [old.id],
  );
  assert.equal((await unreadFor(tom, 'Tom', 'tester'))[tc4], undefined);
  await post(dev, { test_case_id: tc4, author_name: 'Dev', author_role: 'dev', body: 'after launch' });
  assert.equal((await unreadFor(tom, 'Tom', 'tester'))[tc4], 1);
});
