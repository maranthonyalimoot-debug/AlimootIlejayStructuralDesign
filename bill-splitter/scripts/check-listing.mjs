// Checks store listing text against each store's character limits.
import { readFileSync } from 'node:fs';

const md = readFileSync(new URL('../store/STORE_LISTING.md', import.meta.url), 'utf8');
const limits = {
  'App name': 30,
  Subtitle: 30,
  'Promotional text': 170,
  Keywords: 100,
  Description: 4000,
  "What's New": 4000,
  'Short description': 80,
};
let failed = false;
const re = /\*\*([^*]+)\*\*[^\n]*\n```\n([\s\S]*?)\n```/g;
for (const [, label, text] of md.matchAll(re)) {
  const limit = limits[label.trim()];
  if (!limit) continue;
  const len = [...text].length;
  const ok = len <= limit;
  if (!ok) failed = true;
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label.trim().padEnd(18)} ${String(len).padStart(4)} / ${limit}`);
  if (label.trim() === 'Keywords' && /\s/.test(text)) {
    failed = true;
    console.log('FAIL Keywords contain spaces');
  }
}
process.exit(failed ? 1 : 0);
