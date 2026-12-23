// Run: node --test tests/quotes.test.js   (sample percentages only)
const test = require('node:test');
const assert = require('node:assert/strict');
const { calcQuote, calcSplit, upgradeSplit, nextQuoteNo, quoteFieldsFromLead, fillQuoteFromLead, projectFieldsFromLead, leadStageForQuote } = require('../alimo-ot-ilejay-pwa/admin/js/quotes.js');
const P = ['A', 'B'];
const quote = (over = {}, split = {}) => ({
  floorArea: 100, rate: 100, minFee: 5000, scaleMinimum: true, printing: 0, directCosts: 0,
  scope: [{ id: 'analysis', on: true, share: 80 }, { id: 'signing', on: true, share: 20 }],
  payments: [{ pct: 33 }, { pct: 33 }, { pct: 34 }],
  split: { who: { find: 'B', business: 'B', software: 'A', run: 'A', sign: 'A', review: 'B' },
    shares: { find: 5, business: 15, run: 30, sign: 20, review: 10 },
    softwareFee: 1000, ...split }, ...over,
});
const sum = (s) => s.totals.A + s.totals.B + s.fund;

test('fee is area times rate, printing on top', () => {
  const c = calcQuote(quote({ printing: 500 }));
  assert.equal(c.fee, 10000); assert.equal(c.total, 10500);
});
test('minimum applies, and scales with scope only when asked', () => {
  const scope = [{ id: 'analysis', on: true, share: 80 }, { id: 'signing', on: false, share: 20 }];
  assert.equal(calcQuote(quote({ floorArea: 10 })).fee, 5000);
  assert.equal(calcQuote(quote({ floorArea: 10, scope })).fee, 4000);
  assert.equal(calcQuote(quote({ floorArea: 10, scope, scaleMinimum: false })).fee, 5000);
});
test('payments always add up to the fee', () => {
  const c = calcQuote(quote({ floorArea: 100.37 }));
  assert.equal(c.payments.reduce((s, p) => s + p.amount, 0), c.fee);
});
test('a 0% final milestone never picks up a rounding peso', () => {
  for (const fee of [10001, 10003, 9999]) {
    const c = calcQuote(quote({ floorArea: 1, rate: fee, payments: [{ pct: 33.5 }, { pct: 33.5 }, { pct: 33 }, { pct: 0 }] }));
    assert.equal(c.payments[3].amount, 0);
    assert.equal(c.payments.reduce((s, p) => s + p.amount, 0), c.fee);
  }
});
test('no scope means no fee', () => {
  assert.equal(calcQuote(quote({ scope: [{ id: 'analysis', on: false, share: 80 }], scaleMinimum: false })).fee, 0);
});
test('split: software is a fixed amount taken off before the percentages', () => {
  const s = calcSplit(quote(), P); // 10,000 fee, 1,000 software, percentages of 9,000
  assert.deepEqual(s.totals, { A: 1000 + 2700 + 1800, B: 450 + 1350 + 900 });
  assert.equal(s.fund, 1800); assert.equal(s.fundPct, 20);
  assert.equal(calcSplit(quote({ floorArea: 500 }), P).lines.find(l => l.id === 'software').amount, 1000);
});
test('split: unused signing goes to the job runner', () => {
  const scope = [{ id: 'analysis', on: true, share: 100 }, { id: 'signing', on: false, share: 0 }];
  const s = calcSplit(quote({ scope }), P);
  assert.equal(s.lines.find(l => l.id === 'run').amount, 4500); assert.equal(sum(s), 10000);
});
test('split: quotes saved in the old format still open', () => {
  const old = quote(); old.split = { who: { find: 'Samantha', business: 'Samantha', software: 'Mar Anthony', run: 'Mar Anthony', sign: 'Mar Anthony' },
    shares: { find: 5, business: 15, software: 10, run: 30, sign: 20, check: 4 }, softwareUsed: true, secondCheck: true };
  const q = upgradeSplit(old);
  assert.equal(q.split.softwareFee, 1000); assert.equal(q.split.shares.sign, 16); assert.equal(q.split.shares.review, 4);
  assert.equal(q.split.who.review, 'Samantha'); assert.equal(upgradeSplit(q), q);
});
test('split: direct costs come off first and nothing is lost', () => {
  const q = quote({ directCosts: 1337, floorArea: 123.45 });
  assert.equal(sum(calcSplit(q, P)), calcQuote(q).fee - 1337);
});
test('quote numbers count up per year', () => {
  const list = [{ quoteNo: 'STK-Q-2026-009' }, { quoteNo: 'STK-Q-2025-050' }];
  assert.equal(nextQuoteNo(list, '2026'), 'STK-Q-2026-010');
  assert.equal(nextQuoteNo(list, '2027'), 'STK-Q-2027-001');
});
test('project facts are read from a converted lead', () => {
  const f = quoteFieldsFromLead({ id: 1, name: 'Ana', company: 'Cruz Homes', notes: 'Project: House\nLocation: Iloilo\nStoreys: 2\nFloor area: 1,200 sq.m.' });
  assert.equal(f.floorArea, 1200); assert.equal(f.location, 'Iloilo'); assert.equal(f.attention, 'Ana');
});
test('switching leads never keeps the previous client\'s details', () => {
  const a = { id: 'a', name: 'Ana', company: 'Cruz Homes', notes: 'Project: House\nLocation: Iloilo\nFloor area: 180 sq.m.' };
  const b = { id: 'b', name: 'Ben', company: '', notes: '' };
  const q = fillQuoteFromLead(fillQuoteFromLead({ description: 'Typed by hand' }, a), b, a);
  assert.deepEqual([q.leadId, q.clientName, q.attention, q.projectName, q.location, q.floorArea], ['b', 'Ben', '', '', '', '']);
  assert.equal(q.description, 'Typed by hand');
});
test('project role and service come from the inquiry', () => {
  assert.deepEqual(projectFieldsFromLead({ notes: 'Role: Developer / Owner\nScope: Structural Design and Analysis Review (New Project)' }),
    { description: 'Owner', serviceAvailed: 'design_analysis_review' });
  assert.deepEqual(projectFieldsFromLead(null), { description: 'Others', serviceAvailed: 'design_analysis' });
});
test('a quote moves its lead forward, and only loses it when no other quote is open', () => {
  const lead = { id: 'a', stage: 'new' };
  const stage = (status, others = [], from = 'new') => leadStageForQuote({ id: 1, status }, { ...lead, stage: from }, others);
  assert.equal(stage('draft'), null); assert.equal(stage('sent'), 'proposal'); assert.equal(stage('sent', [], 'won'), null);
  assert.equal(stage('accepted'), 'won'); assert.equal(stage('lost'), 'lost');
  assert.equal(stage('lost', [{ id: 2, leadId: 'a', status: 'sent' }]), null);
});
