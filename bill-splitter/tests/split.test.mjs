import { test } from 'node:test';
import assert from 'node:assert/strict';
import { allocate, computeBill, settle, toCents, groupBalances } from '../www/js/split.js';

const sum = (a) => a.reduce((x, y) => x + y, 0);
const people = [
  { id: 'a', name: 'Ana' },
  { id: 'b', name: 'Ben' },
  { id: 'c', name: 'Cara' },
];

test('allocate always sums exactly', () => {
  assert.deepEqual(allocate(100, [1, 1, 1]), [34, 33, 33]);
  assert.equal(sum(allocate(100001, [3, 7, 11, 13])), 100001);
  assert.deepEqual(allocate(0, [1, 2]), [0, 0]);
  assert.deepEqual(allocate(10, [0, 0]), [5, 5]);
  assert.deepEqual(allocate(10, [0, 1]), [0, 10]);
  assert.deepEqual(allocate(-10, [1, 1, 1]), [-4, -3, -3]);
});

test('toCents parses typed money', () => {
  assert.equal(toCents('1,234.56'), 123456);
  assert.equal(toCents('₱99'), 9900);
  assert.equal(toCents(''), 0);
  assert.equal(toCents('0.1'), 10);
});

test('equal split of a total with service charge', () => {
  const r = computeBill({
    people,
    mode: 'total',
    total: 100000,
    totalSplit: 'equal',
    extras: { servicePct: 10 },
    paidBy: 'a',
  });
  assert.equal(r.grandTotal, 110000);
  assert.deepEqual(
    r.perPerson.map((p) => p.total),
    [36667, 36667, 36666]
  );
  assert.equal(sum(r.perPerson.map((p) => p.total)), r.grandTotal);
  assert.deepEqual(r.transfers, [
    { from: 'b', to: 'a', amount: 36667 },
    { from: 'c', to: 'a', amount: 36666 },
  ]);
});

test('itemized split with shared item and proportional extras', () => {
  const r = computeBill({
    people,
    mode: 'items',
    items: [
      { id: '1', name: 'Steak', price: 60000, people: ['a'] },
      { id: '2', name: 'Pasta', price: 30000, people: ['b'] },
      { id: '3', name: 'Nachos', price: 30000, people: ['a', 'b', 'c'] },
    ],
    extras: { servicePct: 10, discount: 1200 },
    paidBy: 'c',
  });
  assert.equal(r.subtotal, 120000);
  assert.equal(r.grandTotal, 120000 + 12000 - 1200);
  const [a, b, c] = r.perPerson;
  assert.equal(a.subtotal, 70000);
  assert.equal(b.subtotal, 40000);
  assert.equal(c.subtotal, 10000);
  assert.equal(a.total + b.total + c.total, r.grandTotal);
  assert.ok(a.total > b.total && b.total > c.total);
  assert.equal(r.warnings.length, 0);
});

test('unassigned items are shared by everyone, with a warning', () => {
  const r = computeBill({
    people,
    mode: 'items',
    items: [{ id: '1', name: 'Rice', price: 300, people: [] }],
    paidBy: 'a',
  });
  assert.deepEqual(
    r.perPerson.map((p) => p.total),
    [100, 100, 100]
  );
  assert.equal(r.warnings[0].code, 'unassigned');
});

test('percent split warns when not 100%', () => {
  const r = computeBill({
    people,
    mode: 'total',
    total: 1000,
    totalSplit: 'percent',
    weights: { a: 50, b: 30, c: 10 },
  });
  assert.equal(r.warnings[0].code, 'percent-sum');
  assert.equal(sum(r.perPerson.map((p) => p.total)), 1000);
});

test('exact amounts warn when they do not match the bill', () => {
  const r = computeBill({
    people,
    mode: 'total',
    total: 1000,
    totalSplit: 'exact',
    exact: { a: 500, b: 300, c: 100 },
  });
  assert.equal(r.warnings[0].code, 'exact-mismatch');
  assert.equal(r.warnings[0].diff, 100);
});

test('several payers settle with the fewest transfers', () => {
  const r = computeBill({
    people,
    mode: 'total',
    total: 90000,
    totalSplit: 'equal',
    multiPay: true,
    paid: { a: 60000, b: 30000 },
  });
  assert.deepEqual(r.transfers, [{ from: 'c', to: 'a', amount: 30000 }]);
});

test('settle produces balanced transfers', () => {
  const t = settle([
    { id: 'a', net: 500 },
    { id: 'b', net: -200 },
    { id: 'c', net: -300 },
  ]);
  assert.equal(sum(t.map((x) => x.amount)), 500);
  assert.ok(t.every((x) => x.to === 'a'));
});

test('receipt check reports the difference', () => {
  const r = computeBill({
    people,
    mode: 'total',
    total: 1000,
    receiptTotal: 1100,
  });
  assert.equal(r.receiptDiff, 100);
});


test('group balances combine bills and recorded payments', () => {
  const group = { people, payments: [] };
  const bills = [
    { people, mode: 'total', total: 90000, totalSplit: 'equal', paidBy: 'a' }, // a +600, b -300, c -300
    { people, mode: 'total', total: 30000, totalSplit: 'equal', paidBy: 'b' }, // b +200, a -100, c -100
  ];
  let g = groupBalances(group, bills);
  assert.equal(g.spent, 120000);
  assert.deepEqual(g.net, { a: 50000, b: -10000, c: -40000 });
  assert.deepEqual(g.transfers, [
    { from: 'c', to: 'a', amount: 40000 },
    { from: 'b', to: 'a', amount: 10000 },
  ]);
  group.payments.push({ from: 'c', to: 'a', amount: 40000 });
  g = groupBalances(group, bills);
  assert.deepEqual(g.transfers, [{ from: 'b', to: 'a', amount: 10000 }]);
});

test('a person left out of one group bill owes nothing for it', () => {
  const group = { people, payments: [] };
  const two = people.slice(0, 2);
  const g = groupBalances(group, [{ people: two, mode: 'total', total: 1000, paidBy: 'a' }]);
  assert.deepEqual(g.net, { a: 500, b: -500, c: 0 });
});

test('group expenses in another currency are converted at the given rate', () => {
  const group = { people, currency: 'PHP', payments: [] };
  const bills = [
    { people, currency: 'USD', rate: 57, mode: 'total', total: 3000, totalSplit: 'equal', paidBy: 'a' }, // $30
    { people, currency: 'USD', mode: 'total', total: 999, paidBy: 'b' }, // no rate yet
  ];
  const g = groupBalances(group, bills);
  assert.equal(g.spent, 171000);
  assert.deepEqual(g.net, { a: 114000, b: -57000, c: -57000 });
  assert.equal(g.unconverted.length, 1);
  assert.equal(Object.values(g.net).reduce((x, y) => x + y, 0), 0);
});

test('converted shares still add up with awkward rates', () => {
  const group = { people, currency: 'PHP', payments: [] };
  const g = groupBalances(group, [{ people, currency: 'JPY', rate: 0.3791, mode: 'total', total: 1234567, paidBy: 'c' }]);
  assert.equal(Object.values(g.net).reduce((x, y) => x + y, 0), 0);
});
