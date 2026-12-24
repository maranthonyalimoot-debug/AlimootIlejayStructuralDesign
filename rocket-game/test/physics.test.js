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

const { createLander, stepLander } = require('../js/physics.js');
// Lands with a given way of pressing; reports the bounces and the time taken.
function land(burning) {
  const s = createLander();
  let bounces = 0, t = 0;
  while (!s.landed && t < 120) { t += 1 / 60; if (stepLander(s, burning(s), 1 / 60) === 'bounce') bounces++; }
  return { landed: s.landed, bounces, t };
}
test('holding the button all the way lands softly', () => {
  const r = land(() => true);
  assert.ok(r.landed && r.bounces === 0 && r.t < 20, JSON.stringify(r));
});
test('slowing down only near the ground lands softly, and sooner', () => {
  const r = land(s => s.alt < 25);
  assert.ok(r.landed && r.bounces === 0 && r.t < land(() => true).t, JSON.stringify(r));
});
test('never pressing bounces, but still ends in a landing', () => {
  const r = land(() => false);
  assert.ok(r.landed && r.bounces >= 1 && r.t < 40, JSON.stringify(r));
});
test('frantic tapping still gets there', () => {
  let n = 0;
  assert.ok(land(() => n++ % 20 < 10).landed);
});
