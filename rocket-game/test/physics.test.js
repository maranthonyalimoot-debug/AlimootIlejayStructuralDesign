// Run with: node --test
const test = require('node:test');
const assert = require('node:assert');
const { fly, ENGINES, MAX_TANKS } = require('../js/physics.js');

const outcome = (engine, tanks) => fly(engine, tanks).status;

test('the little engine lifts one tank, but not a taller rocket', () => {
  assert.equal(outcome(0, 1), 'empty');
  for (let t = 2; t <= MAX_TANKS; t++) assert.equal(outcome(0, t), 'heavy');
});
test('one or two tanks never reach the star', () => {
  for (let e = 0; e < ENGINES.length; e++) for (const t of [1, 2]) assert.notEqual(outcome(e, t), 'star');
});
test('the middle engine wins with three or four tanks, not five', () => {
  assert.deepEqual([3, 4, 5].map(t => outcome(1, t)), ['star', 'star', 'empty']);
});
test('the big engine wins with three or more, so its advice always works', () => {
  assert.deepEqual([3, 4, 5].map(t => outcome(2, t)), ['star', 'star', 'star']);
});
test('no flight drags on for a small child', () => {
  for (let e = 0; e < ENGINES.length; e++) for (let t = 1; t <= MAX_TANKS; t++) assert.ok(fly(e, t).t < 25);
});
