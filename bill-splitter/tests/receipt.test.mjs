import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseReceipt } from '../www/js/receipt.js';

test('parses a typical restaurant receipt', () => {
  const text = `MANAM COMFORT FILIPINO
TIN 123-456-789-000
Table 12   Guests 4
1 Crispy Sisig        380.00
1 Kare-Kare           620.00
2 Iced Tea @ 95.00    190.00
1 Ube Champorado      260.00
SUBTOTAL            1,450.00
Service Charge 10%    145.00
VATable Sales       1,294.64
VAT 12%               155.36
TOTAL               1,595.00
CASH                2,000.00
CHANGE                405.00
Thank you!`;
  const r = parseReceipt(text);
  assert.deepEqual(
    r.items.map((i) => [i.name, i.price]),
    [
      ['Crispy Sisig', 38000],
      ['Kare-Kare', 62000],
      ['2× Iced Tea', 19000],
      ['Ube Champorado', 26000],
    ]
  );
  assert.equal(r.total, 159500);
  assert.equal(r.servicePct, 10);
});

test('ignores noise and handles currency marks', () => {
  const r = parseReceipt(`Burger ₱ 250.00\n12.00\n--------\nFries P120\nGrand Total 370.00`);
  assert.deepEqual(r.items.map((i) => i.price), [25000, 12000]);
  assert.equal(r.total, 37000);
});

test('a unit price before the line total is not read as thousands', () => {
  const r = parseReceipt('2 Garlic Rice @ 60 120.00\n1 Lechon Kawali 1,250.00');
  assert.deepEqual(r.items.map((i) => [i.name, i.price]), [['2× Garlic Rice', 12000], ['Lechon Kawali', 125000]]);
});
