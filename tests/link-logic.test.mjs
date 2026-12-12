import { test } from 'node:test';
import assert from 'node:assert/strict';
import { testAddress, autoRole, LAST_ROLE_KEY, linkIdOf, pickerAddress, wantsPicker } from '../link-logic.js';

test('testAddress: session, test and tab, with no role so anyone can open it', () => {
  assert.equal(testAddress({ sessionId: 's1', testId: 'T-4', tab: 'Dane' }), '?session=s1&test=T-4&tab=Dane');
  assert.equal(testAddress({ sessionId: 's1', testId: 'SA 01', tab: 'Mary Ann' }), '?session=s1&test=SA%2001&tab=Mary%20Ann');
  assert.equal(testAddress({ sessionId: 's1', testId: 'T-4', tab: '' }), '?session=s1&test=T-4');
  assert.equal(testAddress({ sessionId: 's1', testId: '', tab: 'Dane' }), '?session=s1');
});

test('autoRole: reopen the role this browser is already signed in as', () => {
  assert.equal(autoRole({ access: ['tester'], saved: { tester: true, dev: false }, last: null }), 'tester');
  assert.equal(autoRole({ access: ['dev'], saved: { tester: false, dev: true }, last: 'tester' }), 'dev');
  assert.equal(autoRole({ access: ['tester', 'dev'], saved: { tester: true, dev: true }, last: 'dev' }), 'dev');
  assert.equal(autoRole({ access: ['admin'], saved: { tester: true, dev: false }, last: null }), 'tester');
});

test('autoRole: show the picker when it is not clear', () => {
  assert.equal(autoRole({ access: [], saved: { tester: true, dev: true }, last: 'dev' }), null); // no access yet
  assert.equal(autoRole({ access: ['tester'], saved: { tester: false, dev: false }, last: 'tester' }), null); // signed out
  assert.equal(autoRole({ access: ['tester', 'dev'], saved: { tester: true, dev: true }, last: null }), null); // both, no last
  assert.equal(LAST_ROLE_KEY('s1'), 'uat-pro-last-role-s1');
});

test('linkIdOf: the test ID, or the internal id when the test has no ID', () => {
  assert.equal(linkIdOf({ id: 'uuid-1', test_id: 'T-4' }), 'T-4');
  assert.equal(linkIdOf({ id: 'uuid-1', test_id: '' }), 'uuid-1');
  assert.equal(linkIdOf({ id: 'uuid-1', test_id: '  ' }), 'uuid-1');
  assert.equal(linkIdOf(null), '');
});

test('after logging out, the role picker shows instead of reopening another role', () => {
  assert.equal(pickerAddress('s1'), '?session=s1&pick=1');
  assert.equal(wantsPicker('?session=s1&pick=1'), true);
  assert.equal(wantsPicker('?session=s1&test=T-4'), false);
});
