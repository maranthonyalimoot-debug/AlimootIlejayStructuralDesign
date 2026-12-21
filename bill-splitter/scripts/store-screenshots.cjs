const { chromium } = require('playwright');
// Regenerates store screenshots with sample data.
// Usage: npm run dev   (in another terminal)
//        node scripts/store-screenshots.cjs
// Needs Playwright with Chromium installed (npx playwright install chromium).
const OUT = process.argv[2] || require('path').join(__dirname, '../store/screenshots');
const sizes = [
  { dir: 'ios-6.9', viewport: { width: 440, height: 956 }, dpr: 3 },
  { dir: 'android-phone', viewport: { width: 360, height: 640 }, dpr: 3 },
];
(async () => {
  const b = await chromium.launch();
  for (const sz of sizes) {
    for (const scheme of ['light', 'dark']) {
      const ctx = await b.newContext({ viewport: sz.viewport, deviceScaleFactor: sz.dpr, isMobile: true, hasTouch: true, colorScheme: scheme });
      const p = await ctx.newPage();
      await p.goto('http://localhost:5600/');
      await p.evaluate(() => localStorage.setItem('hatian.v1', JSON.stringify({ bills: [], groups: [], recent: [], settings: { currency: 'PHP', myName: 'Pat' } })));
      await p.reload();
      await p.addStyleTag({ content: '.toast{display:none!important} *{caret-color:transparent!important}' });
      const shot = async (name) => {
        if (scheme === 'dark' && !['3-settle'].includes(name)) return;
        await p.evaluate(() => document.activeElement?.blur());
        await p.waitForTimeout(150);
        await p.screenshot({ path: `${OUT}/${sz.dir}/${name}${scheme === 'dark' ? '-dark' : ''}.png` });
      };
      // Group with two expenses
      await p.click('text=New group');
      await p.fill('#group-name', 'Siargao trip');
      for (const n of ['Bea', 'Carlo', 'Jen']) { await p.fill('#new-member', n); await p.press('#new-member', 'Enter'); }
      const expense = async (title, amount, payer, drop) => {
        await p.click('text=Add expense');
        await p.waitForSelector('#total-input');
        await p.fill('.title-input', title);
        if (drop) { await p.click('[data-step="people"]'); await p.click(`[aria-label="Remove ${drop}"]`); await p.click('.bottombar >> text=Next'); }
        await p.fill('#total-input', amount);
        await p.click('text=See who owes'); await p.waitForSelector('.total-card .grand');
        await p.click(`.chip.person:has-text("${payer}")`);
        await p.click('text=Save to group'); await p.waitForSelector('#group-name');
      };
      await expense('Villa, 3 nights', '14400', 'Pat');
      await expense('Island hopping', '6000', 'Bea');
      await expense('Seafood dinner', '3150', 'Carlo', 'Jen');
      await p.evaluate(() => window.scrollTo(0, 0));
      await shot('4-group');
      await p.click('[aria-label="Back to home"]');
      // One-off itemized split
      await p.click('text=New split');
      await p.fill('.title-input', 'Dinner at Manam');
      for (const n of ['Bea', 'Carlo', 'Jen']) { await p.fill('#new-person', n); await p.press('#new-person', 'Enter'); }
      await shot('2-people');
      await p.click('.bottombar >> text=Next');
      await p.click('[data-mode="items"]');
      const items = [['Crispy sisig', '380', ['Pat', 'Bea']], ['Kare-kare', '620', ['Pat', 'Bea', 'Carlo', 'Jen']], ['Adobo flakes', '340', ['Carlo']], ['Ube champorado', '260', ['Jen']]];
      for (let i = 0; i < items.length; i++) {
        if (i > 0) await p.click('text=Add item');
        const card = p.locator('.item').nth(i);
        await card.locator('.item-name').fill(items[i][0]);
        await card.locator('[data-field="item-price"]').fill(items[i][1]);
        if (items[i][2].length === 4) await card.locator('.eater.all').click();
        else for (const n of items[i][2]) await card.locator(`.eater[aria-label="${n}"]`).click();
      }
      await p.click('.extras-head');
      await p.click('[data-key="servicePct"][data-value="10"]');
      await p.click('.extras-head');
      await p.evaluate(() => window.scrollTo(0, 0));
      await shot('1-items');
      await p.click('text=See who owes'); await p.waitForSelector('.total-card .grand');
      await p.click('.chip.person:has-text("Pat")');
      await p.locator('[data-action="mark-paid"]').first().click();
      await p.evaluate(() => window.scrollTo(0, 0));
      await shot('3-settle');
      await p.click('text=Done');
      await p.waitForSelector('.bill-row');
      await shot('5-home');
      // Partial payment sheet
      await p.click('[data-action="open-group"]');
      await p.click('text=Record a different amount');
      await p.fill('#p-amt', '1500');
      await shot('6-payment');
      await ctx.close();
    }
  }
  await b.close();
})();
