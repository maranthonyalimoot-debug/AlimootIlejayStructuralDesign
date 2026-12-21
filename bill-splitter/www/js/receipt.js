// Turns OCR text from a receipt into items, plus the total and service
// charge when they can be found. Pure function, tested in Node.

const SKIP = /\b(sub\s*-?\s*total|total|vat|tax|service|svc|s\.?c\.?|change|cash|card|credit|debit|gcash|maya|amount\s*due|balance|tender|discount|disc|less|vatable|exempt|zero[\s-]*rated|pwd|senior|tip|gratuity|due|paid|payment|qty|item\(s\)|items|no\.?\s*of|table|guest|pax|or\s*#|invoice|tin|cashier|server|thank)\b/i;
const PRICE = /(?:₱|php|p)?\s*(\d{1,3}(?:,\d{3})*(?:[.,]\d{2})|\d+[.,]\d{2}|\d{2,6})\s*[a-z]{0,2}\s*$/i;

function toCents(s) {
  let t = s.replace(/\s/g, '');
  // "1,234.50" or "1234,50"
  if (/,\d{2}$/.test(t) && !/\.\d{2}$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
  t = t.replace(/,/g, '');
  const n = parseFloat(t);
  return Number.isFinite(n) ? Math.round(n * 100) : 0;
}

function cleanName(s) {
  return s
    .replace(/[|_=~*<>{}[\]\\]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .replace(/^[\s.:,-]+|[\s.:,@-]+$/g, '')
    .trim();
}

export function parseReceipt(text) {
  const items = [];
  let total = 0;
  let service = 0;
  let subtotal = 0;
  for (const raw of String(text || '').split(/\r?\n/)) {
    const line = raw.trim();
    if (line.length < 3) continue;
    const m = line.match(PRICE);
    if (!m) continue;
    const amount = toCents(m[1]);
    const label = line.slice(0, m.index).trim();
    if (!amount || amount > 10_000_000) continue;
    if (/sub\s*-?\s*total/i.test(label)) {
      subtotal = amount;
      continue;
    }
    if (/\b(grand\s*total|total\s*(amount|due|bill)?|amount\s*due)\b/i.test(label)) {
      total = Math.max(total, amount);
      continue;
    }
    if (/\b(service|svc)\b/i.test(label)) {
      service = amount;
      continue;
    }
    if (SKIP.test(label)) continue;
    let name = cleanName(label);
    // A bare price with no letters is not an item ("12.00")
    if (!/[a-z]{2,}/i.test(name)) continue;
    // Leading quantity: "2 Iced tea", "2x Iced tea", "2 @ 60.00 Iced tea"
    name = name.replace(/^(\d{1,2})\s*(?:x|pcs?|@)?\s+/i, (all, q) => (Number(q) > 1 ? `${q}× ` : ''));
    name = name.replace(/\s*(?:@|x)?\s*\d+(?:[.,]\d{2})?\s*$/i, '').trim(); // trailing unit price
    items.push({ name: name.slice(0, 60), price: amount });
  }
  const itemsSum = items.reduce((a, b) => a + b.price, 0);
  const base = subtotal || itemsSum;
  const servicePct = service && base ? Math.round((service / base) * 1000) / 10 : 0;
  return { items, total, servicePct, itemsSum };
}
