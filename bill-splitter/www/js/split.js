// Pure bill-splitting math. No DOM, no storage: everything here is testable
// in Node (see tests/split.test.mjs). All money is handled in integer cents
// so totals always add up exactly.

/**
 * Split `total` cents into integer parts proportional to `weights`, using the
 * largest-remainder method so the parts always sum to exactly `total`.
 * If every weight is zero, the total is split equally.
 */
export function allocate(total, weights) {
  const n = weights.length;
  if (n === 0) return [];
  if (total < 0) return allocate(-total, weights).map((v) => (v === 0 ? 0 : -v));
  let w = weights.map((x) => (Number.isFinite(x) && x > 0 ? x : 0));
  let sum = w.reduce((a, b) => a + b, 0);
  if (sum === 0) {
    w = w.map(() => 1);
    sum = n;
  }
  const exact = w.map((x) => (total * x) / sum);
  const parts = exact.map(Math.floor);
  let left = total - parts.reduce((a, b) => a + b, 0);
  const order = exact
    .map((x, i) => ({ i, frac: x - Math.floor(x), w: w[i] }))
    .filter((o) => o.w > 0)
    .sort((a, b) => b.frac - a.frac || a.i - b.i);
  for (let k = 0; left > 0 && order.length; k = (k + 1) % order.length, left--) {
    parts[order[k].i] += 1;
  }
  return parts;
}

/** Parse user-typed money ("1,234.5", "₱99") into integer cents. */
export function toCents(input) {
  if (typeof input === 'number') return Math.round(input * 100);
  const cleaned = String(input ?? '').replace(/[^0-9.\-]/g, '');
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? Math.round(n * 100) : 0;
}

export function pct(value) {
  const n = parseFloat(value);
  return Number.isFinite(n) && n > 0 ? n : 0;
}

/**
 * Compute everything the UI needs for one bill.
 *
 * bill = {
 *   people: [{ id, name }],
 *   mode: 'total' | 'items',
 *   total: cents,                       // mode 'total': amount before extras
 *   totalSplit: 'equal'|'exact'|'percent'|'shares',
 *   weights: { [pid]: number },         // percent or shares
 *   exact: { [pid]: cents },
 *   items: [{ id, name, price: cents, people: [pid] }],
 *   extras: { servicePct, taxPct, tipPct, tipAmount: cents, discount: cents },
 *   paidBy: pid | null, multiPay: bool, paid: { [pid]: cents },
 *   receiptTotal: cents | null,
 * }
 */
export function computeBill(bill) {
  const people = bill.people || [];
  const ids = people.map((p) => p.id);
  const warnings = [];
  const itemsByPerson = Object.fromEntries(ids.map((id) => [id, []]));

  // 1. Subtotal per person (before service, tax, tip, discount).
  let subs = ids.map(() => 0);
  // Unrounded shares, used as weights for the final allocation so equal
  // splits stay equal to the centavo after extras are added.
  let fine = ids.map(() => 0);
  let subtotal = 0;

  if (bill.mode === 'items') {
    let unassigned = 0;
    for (const item of bill.items || []) {
      const price = Math.max(0, item.price || 0);
      if (!price) continue;
      let sharers = (item.people || []).filter((id) => ids.includes(id));
      if (sharers.length === 0) {
        unassigned++;
        sharers = ids.slice();
      }
      const parts = allocate(price, sharers.map(() => 1));
      sharers.forEach((id, k) => {
        subs[ids.indexOf(id)] += parts[k];
        fine[ids.indexOf(id)] += price / sharers.length;
        itemsByPerson[id].push({
          name: item.name || 'Item',
          amount: parts[k],
          sharedWith: sharers.length,
        });
      });
      subtotal += price;
    }
    if (unassigned) {
      warnings.push({
        code: 'unassigned',
        text: `${unassigned} item${unassigned > 1 ? 's' : ''} not assigned, so split among everyone`,
      });
    }
  } else {
    const split = bill.totalSplit || 'equal';
    if (split === 'exact') {
      subs = ids.map((id) => Math.max(0, (bill.exact || {})[id] || 0));
      subtotal = subs.reduce((a, b) => a + b, 0);
      fine = subs.slice();
      const target = Math.max(0, bill.total || 0);
      if (target && subtotal !== target) {
        warnings.push({
          code: 'exact-mismatch',
          diff: target - subtotal,
          text: subtotal < target ? 'Amounts are short of the bill' : 'Amounts are more than the bill',
        });
      }
    } else {
      subtotal = Math.max(0, bill.total || 0);
      const weights =
        split === 'equal' ? ids.map(() => 1) : ids.map((id) => pct((bill.weights || {})[id]));
      if (split === 'percent') {
        const sumPct = weights.reduce((a, b) => a + b, 0);
        if (Math.abs(sumPct - 100) > 0.001) {
          warnings.push({
            code: 'percent-sum',
            text: `Percentages add up to ${round2(sumPct)}%, not 100%`,
          });
        }
      }
      subs = allocate(subtotal, weights);
      fine = weights;
    }
  }

  // 2. Extras, applied to the whole bill, then shared in proportion to
  //    what each person ordered.
  const ex = bill.extras || {};
  const service = Math.round((subtotal * pct(ex.servicePct)) / 100);
  const tax = Math.round((subtotal * pct(ex.taxPct)) / 100);
  const tip = Math.round((subtotal * pct(ex.tipPct)) / 100) + Math.max(0, ex.tipAmount || 0);
  const discount = Math.min(Math.max(0, ex.discount || 0), subtotal + service + tax + tip);
  const grandTotal = subtotal + service + tax + tip - discount;

  const totals = allocate(grandTotal, fine);
  const perPerson = people.map((p, i) => ({
    id: p.id,
    name: p.name,
    subtotal: subs[i],
    extras: totals[i] - subs[i],
    total: totals[i],
    items: itemsByPerson[p.id],
  }));

  // 3. Who paid what.
  const paid = Object.fromEntries(ids.map((id) => [id, 0]));
  if (bill.multiPay) {
    for (const id of ids) paid[id] = Math.max(0, (bill.paid || {})[id] || 0);
    const paidSum = Object.values(paid).reduce((a, b) => a + b, 0);
    if (paidSum !== grandTotal) {
      warnings.push({
        code: 'paid-mismatch',
        diff: grandTotal - paidSum,
        text:
          paidSum < grandTotal
            ? 'Payments are short of the total'
            : 'Payments are more than the total',
      });
    }
  } else {
    const payer = ids.includes(bill.paidBy) ? bill.paidBy : ids[0];
    if (payer) paid[payer] = grandTotal;
  }
  perPerson.forEach((p) => (p.paid = paid[p.id]));

  // 4. Receipt check.
  let receiptDiff = null;
  if (bill.receiptTotal) receiptDiff = bill.receiptTotal - grandTotal;

  return {
    subtotal,
    service,
    tax,
    tip,
    discount,
    grandTotal,
    perPerson,
    transfers: settle(perPerson.map((p) => ({ id: p.id, net: p.paid - p.total }))),
    receiptDiff,
    warnings,
  };
}

/**
 * Fewest-payments settlement: match the biggest debtor with the biggest
 * creditor until everyone is square. `balances` are { id, net } where net > 0
 * means the person is owed money.
 */
export function settle(balances) {
  const creditors = balances.filter((b) => b.net > 0).map((b) => ({ ...b }));
  const debtors = balances.filter((b) => b.net < 0).map((b) => ({ id: b.id, net: -b.net }));
  const out = [];
  creditors.sort((a, b) => b.net - a.net);
  debtors.sort((a, b) => b.net - a.net);
  let i = 0;
  let j = 0;
  while (i < debtors.length && j < creditors.length) {
    const amount = Math.min(debtors[i].net, creditors[j].net);
    if (amount > 0) out.push({ from: debtors[i].id, to: creditors[j].id, amount });
    debtors[i].net -= amount;
    creditors[j].net -= amount;
    if (debtors[i].net === 0) i++;
    if (creditors[j].net === 0) j++;
  }
  return out;
}

export const transferKey = (t) => `${t.from}>${t.to}`;

function round2(n) {
  return Math.round(n * 100) / 100;
}

export const CURRENCIES = {
  PHP: { symbol: '₱', locale: 'en-PH' },
  USD: { symbol: '$', locale: 'en-US' },
  EUR: { symbol: '€', locale: 'de-DE' },
  GBP: { symbol: '£', locale: 'en-GB' },
  SGD: { symbol: 'S$', locale: 'en-SG' },
  JPY: { symbol: '¥', locale: 'ja-JP' },
  AUD: { symbol: 'A$', locale: 'en-AU' },
  CAD: { symbol: 'C$', locale: 'en-CA' },
};

export function formatMoney(cents, currency = 'PHP') {
  const c = CURRENCIES[currency] || CURRENCIES.PHP;
  const sign = cents < 0 ? '−' : '';
  const abs = Math.abs(cents) / 100;
  const decimals = currency === 'JPY' ? 0 : 2;
  const num = abs.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  return `${sign}${c.symbol}${num}`;
}

/**
 * Running balances for a group across many bills, plus recorded payments.
 * net > 0: the person is owed money; net < 0: they owe.
 *
 * group = { people: [{ id }], payments: [{ from, to, amount }] }
 */
export function groupBalances(group, bills) {
  const net = Object.fromEntries(group.people.map((p) => [p.id, 0]));
  let spent = 0;
  const unconverted = [];
  for (const b of bills) {
    const r = computeBill(b);
    const rate = !group.currency || !b.currency || b.currency === group.currency ? 1 : Number(b.rate) || 0;
    if (!rate) {
      unconverted.push(b);
      continue;
    }
    // Convert once at the total, then share it out so the converted
    // amounts still add up exactly.
    const total = Math.round(r.grandTotal * rate);
    const owed = rate === 1 ? r.perPerson.map((p) => p.total) : allocate(total, r.perPerson.map((p) => p.total));
    const paidSum = r.perPerson.reduce((a, p) => a + p.paid, 0);
    const paid =
      rate === 1
        ? r.perPerson.map((p) => p.paid)
        : paidSum === r.grandTotal
          ? allocate(total, r.perPerson.map((p) => p.paid))
          : r.perPerson.map((p) => Math.round(p.paid * rate));
    spent += total;
    r.perPerson.forEach((p, i) => {
      if (!(p.id in net)) net[p.id] = 0;
      net[p.id] += paid[i] - owed[i];
    });
  }
  for (const pay of group.payments || []) {
    if (pay.from in net) net[pay.from] += pay.amount;
    if (pay.to in net) net[pay.to] -= pay.amount;
  }
  const transfers = settle(Object.entries(net).map(([id, n]) => ({ id, net: n })));
  return { net, spent, transfers, unconverted };
}

/** Spending per category for a list of bills, largest first. */
export function byCategory(bills, convert = (b, cents) => cents) {
  const sums = {};
  for (const b of bills) {
    const k = b.category || 'other';
    sums[k] = (sums[k] || 0) + convert(b, computeBill(b).grandTotal);
  }
  return Object.entries(sums)
    .map(([key, amount]) => ({ key, amount }))
    .sort((a, b) => b.amount - a.amount);
}
