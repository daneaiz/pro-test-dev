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
