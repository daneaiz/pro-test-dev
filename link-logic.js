// Links to one test, kept in the browser's address bar.

// The address while a test is open. It carries no role (tester / developer), so a link copied
// by a developer works for a tester too: they just sign in as themselves.
export const testAddress = ({ sessionId, testId, tab }) =>
  `?session=${encodeURIComponent(sessionId)}` +
  (testId ? `&test=${encodeURIComponent(testId)}` + (tab ? `&tab=${encodeURIComponent(tab)}` : '') : '');

// The role this browser last opened a session as.
export const LAST_ROLE_KEY = (sessionId) => `uat-pro-last-role-${sessionId}`;

// On a link without a role: reopen the role this browser is already signed in as (it has access
// and a saved name). If it is signed in as both, use the last one; otherwise show the picker.
export const autoRole = ({ access, saved, last }) => {
  let can = (r) => (access.includes(r) || access.includes('admin')) && saved[r];
  let both = ['tester', 'dev'].filter(can);
  if (both.length === 1) return both[0];
  if (both.length === 2 && both.includes(last)) return last;
  return null;
};

// What a link uses to name a test: its test ID, or its internal id when the sheet gave it none.
export const linkIdOf = (tc) => (tc ? String(tc.test_id || '').trim() || tc.id || '' : '');

// Logging out goes to the role picker, which must not reopen another saved role straight away.
export const pickerAddress = (sessionId) => `?session=${encodeURIComponent(sessionId)}&pick=1`;
export const wantsPicker = (search) => new URLSearchParams(search).has('pick');
