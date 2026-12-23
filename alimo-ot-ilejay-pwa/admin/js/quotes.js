// ---- Quotes: fee calculation, editor, partner split, client print view ----
// Rates and partner shares are NOT in this file: this code is publicly
// downloadable. They live in the `quote_settings` table (RLS-protected), and
// each quote stores its own copy so later changes never alter an old quote.

const QUOTE_STATUSES = [
  { id: 'draft', label: 'Draft' },
  { id: 'sent', label: 'Sent' },
  { id: 'accepted', label: 'Accepted' },
  { id: 'lost', label: 'Lost' },
];

const QUOTE_SCOPE = [
  { id: 'analysis', label: 'Structural modeling and analysis' },
  { id: 'design', label: 'Member and foundation design' },
  { id: 'report', label: 'Structural calculation report' },
  { id: 'drawings', label: 'Structural drawings' },
  { id: 'signing', label: 'Signing and sealing by a licensed civil engineer' },
];

const QUOTE_MILESTONES = [
  'Downpayment on signed conforme',
  'Framing plans and preliminary design',
  'Final drawings and calculations',
  'End of construction-phase support',
];

const QUOTE_ROLES = [
  { id: 'find', label: 'Finding the client' },
  { id: 'business', label: 'Contracts, proposals, marketing' },
  { id: 'run', label: 'Running the job' },
  { id: 'sign', label: 'Engineer of record' },
  { id: 'review', label: 'Review' },
];

const QUOTE_TERMS = [
  'Fees do not include applicable taxes.',
  'Printing and delivery are billed at cost.',
  'Not included: geotechnical investigation, surveys, architectural and MEP design, site supervision, and permit fees and processing.',
  'The fee covers up to 2 rounds of revisions based on consolidated comments. Changes to layout, height, occupancy or loading after design starts are quoted separately.',
  'The client provides the architectural plans and geotechnical report. Late inputs extend the schedule by the same period.',
  'Signed and sealed documents are released once the corresponding payment is received.',
].join('\n');

const PARTNER_FULL_NAMES = { 'Mar Anthony': 'Mar Anthony Alimo-ot', Samantha: 'Samantha Ilejay' };

const n0 = (v) => { const n = Number(v); return Number.isFinite(n) ? n : 0; };

// ---- Pure calculations (covered by tests/quotes.test.js) ----
function calcQuote(q) {
  const items = q.scope || [];
  const all = items.reduce((s, i) => s + n0(i.share), 0);
  const covered = all > 0 ? items.filter(i => i.on).reduce((s, i) => s + n0(i.share), 0) / all : 0;
  const areaFee = n0(q.floorArea) * n0(q.rate) * covered;
  const minimum = covered === 0 ? 0 : n0(q.minFee) * (q.scaleMinimum ? covered : 1);
  const fee = Math.round(Math.max(areaFee, minimum));
  const total = fee + n0(q.printing);

  const ms = q.payments || [];
  // The last milestone that is actually charged absorbs the rounding.
  const lastPaid = ms.reduce((last, m, i) => (n0(m.pct) > 0 ? i : last), ms.length - 1);
  let paid = 0;
  const payments = ms.map((m, i) => {
    const amount = i === lastPaid ? fee - paid : Math.round(fee * n0(m.pct) / 100);
    paid += amount;
    return { ...m, amount };
  });
  const paymentPct = ms.reduce((s, m) => s + n0(m.pct), 0);
  return { covered, areaFee, minimum, fee, total, payments, paymentPct, minimumApplies: fee > 0 && minimum > areaFee };
}

function calcSplit(q, partners) {
  const s = q.split || {};
  const share = s.shares || {};
  const who = s.who || {};
  const { fee } = calcQuote(q);
  // Software is a fixed amount, like an outsourced drafting bill, so it comes
  // off before the percentages are applied.
  const software = n0(s.softwareFee);
  const pool = fee - n0(q.directCosts);
  const base = pool - software;
  const signing = !!(q.scope || []).find(i => i.id === 'signing')?.on;
  const part = (pct) => Math.round(base * pct / 100);

  const lines = [
    { id: 'software', who: who.software, amount: software },
    { id: 'find', who: who.find, amount: part(n0(share.find)) },
    { id: 'business', who: who.business, amount: part(n0(share.business)) },
    // Without signing in the scope, that share goes to whoever runs the job.
    { id: 'run', who: who.run, amount: part(n0(share.run) + (signing ? 0 : n0(share.sign))) },
    { id: 'sign', who: who.sign, amount: signing ? part(n0(share.sign)) : 0 },
    { id: 'review', who: who.review, amount: part(n0(share.review)) },
  ];

  const totals = Object.fromEntries(partners.map(p => [p, 0]));
  lines.forEach(l => { if (l.who in totals) totals[l.who] += l.amount; });
  const fund = pool - lines.reduce((sum, l) => sum + l.amount, 0);
  const sharePct = QUOTE_ROLES.reduce((sum, r) => sum + n0(share[r.id]), 0);
  return { base, lines, totals, fund, fundPct: 100 - sharePct };
}

// Quotes saved before software became a fixed amount: turn its percentage into
// pesos, and split the old second check out of the signing share.
function upgradeSplit(q) {
  const s = q.split || {};
  if (s.softwareFee !== undefined) return q;
  const { software = 0, check = 0, ...shares } = s.shares || {};
  const { softwareUsed, secondCheck, ...rest } = s;
  const who = s.who || {};
  const checked = secondCheck && who.run === who.sign ? Math.min(n0(check), n0(shares.sign)) : 0;
  const pool = calcQuote(q).fee - n0(q.directCosts);
  return { ...q, split: {
    ...rest,
    who: { ...who, review: who.sign === 'Samantha' ? 'Mar Anthony' : 'Samantha' },
    shares: { ...shares, sign: n0(shares.sign) - checked, review: checked },
    softwareFee: softwareUsed ? Math.round(pool * n0(software) / 100) : 0,
  } };
}

function nextQuoteNo(quotes, year) {
  const prefix = `STK-Q-${year}-`;
  const last = quotes.filter(q => (q.quoteNo || '').startsWith(prefix))
    .reduce((m, q) => Math.max(m, parseInt(q.quoteNo.slice(prefix.length), 10) || 0), 0);
  return prefix + String(last + 1).padStart(3, '0');
}

// Pull project facts back out of the notes that inquirySummary() wrote.
function leadFact(lead, label) {
  return (lead?.notes || '').match(new RegExp(`^${label}: (.+)$`, 'm'))?.[1].trim() || '';
}
function quoteFieldsFromLead(lead) {
  const storeys = leadFact(lead, 'Storeys');
  return {
    leadId: lead.id,
    clientName: lead.company || lead.name || '',
    attention: lead.company ? lead.name : '',
    projectName: leadFact(lead, 'Project'),
    location: leadFact(lead, 'Location'),
    description: [leadFact(lead, 'Structure'), storeys && `${storeys} ${storeys === '1' ? 'storey' : 'storeys'}`].filter(Boolean).join(', '),
    floorArea: parseFloat(leadFact(lead, 'Floor area').replace(/,/g, '')) || '',
  };
}

// Facts from the new lead replace what is there. Where it has none, a value
// typed by hand stays, but one that came from the previous lead is cleared.
function fillQuoteFromLead(quote, lead, previousLead) {
  const before = previousLead ? quoteFieldsFromLead(previousLead) : {};
  const out = { ...quote };
  Object.entries(quoteFieldsFromLead(lead)).forEach(([k, v]) => {
    if (v !== '') out[k] = v;
    else if (before[k] && out[k] === before[k]) out[k] = '';
  });
  return out;
}

const isReviewRequest = (lead) => /review/i.test(leadFact(lead, 'Scope'));

function projectFieldsFromLead(lead) {
  const role = leadFact(lead, 'Role');
  return {
    description: { Architect: 'Architect', 'Developer / Owner': 'Owner', Engineer: 'Engineer' }[role] || 'Others',
    serviceAvailed: isReviewRequest(lead) ? 'design_analysis_review' : 'design_analysis',
  };
}

// Where a quote's new status should move its lead, or null to leave it alone.
function leadStageForQuote(quote, lead, quotes) {
  const others = quotes.filter(q => q.id !== quote.id && String(q.leadId) === String(lead.id));
  let stage = null;
  if (quote.status === 'accepted') stage = 'won';
  else if (quote.status === 'sent' && lead.stage !== 'won') stage = 'proposal';
  else if (quote.status === 'lost' && others.every(q => q.status === 'lost')) stage = 'lost';
  return stage === lead.stage ? null : stage;
}

if (typeof module !== 'undefined') {
  module.exports = { calcQuote, calcSplit, upgradeSplit, nextQuoteNo, quoteFieldsFromLead, fillQuoteFromLead, projectFieldsFromLead, leadStageForQuote };
}

// ---- Editor state ----
let quotesCache = [];
let quoteSettings = null;
let quotesError = null;
let quoteDraft = null; // the quote open in the editor, or null for the list
let quoteDirty = false;

async function loadQuotes() {
  // Kept apart from the other tabs' data so that a missing table (migration
  // not run yet) only affects this tab, not the whole dashboard.
  try {
    [quotesCache, quoteSettings] = await Promise.all([Store.listQuotes(), Store.getQuoteSettings()]);
    quotesError = null;
  } catch (err) {
    quotesError = err;
  }
}

function blankQuote() {
  const d = quoteSettings || {};
  const [mar, sam] = Store.ASSIGNEES;
  return {
    id: null, quoteNo: null, quoteDate: todayStr(), status: 'draft', leadId: null,
    clientName: '', attention: '', projectName: '', location: '', description: '',
    floorArea: '', rate: d.rate ?? 0, minFee: d.minFee ?? 0, scaleMinimum: d.scaleMinimum ?? true,
    printing: 0, directCosts: 0, validityDays: 30, terms: QUOTE_TERMS,
    scope: QUOTE_SCOPE.map(s => ({ ...s, on: true, share: d.scopeShares?.[s.id] ?? 20 })),
    payments: QUOTE_MILESTONES.map((label, i) => ({ label, pct: d.paymentPcts?.[i] ?? 25 })),
    split: {
      who: { find: sam, business: sam, software: mar, run: mar, sign: mar, review: sam },
      shares: Object.fromEntries(QUOTE_ROLES.map(r => [r.id, d.roleShares?.[r.id] ?? 0])),
      softwareFee: d.softwareFee ?? 0,
    },
  };
}

const leadById = (id) => leadsCache.find(l => String(l.id) === String(id)) || null;
const quoteStatusLabel = (id) => QUOTE_STATUSES.find(s => s.id === id)?.label || id;
function quotesForLead(leadId) {
  return quotesCache.filter(q => String(q.leadId) === String(leadId))
    .sort((a, b) => a.quoteNo.localeCompare(b.quoteNo));
}

function openQuote(id, lead) {
  const saved = quotesCache.find(q => q.id === id);
  quoteDraft = saved ? upgradeSplit(JSON.parse(JSON.stringify(saved))) : blankQuote();
  if (!saved && lead) quoteDraft = fillQuoteFromLead(quoteDraft, lead);
  quoteDirty = !saved && !!lead;
  renderQuotes(true);
  window.scrollTo(0, 0);
}

function closeQuote() {
  if (quoteDirty && !confirm('Leave without saving your changes?')) return;
  quoteDraft = null;
  renderQuotes(true);
}

const peso = (n) => `₱${Math.round(n0(n)).toLocaleString('en-PH')}`;
const optionsHtml = (list, sel) => list.map(o => {
  const [v, l] = typeof o === 'string' ? [o, o] : [o.id, o.label];
  return `<option value="${escapeHtml(v)}" ${v === sel ? 'selected' : ''}>${escapeHtml(l)}</option>`;
}).join('');

// ---- Rendering ----
function renderQuotes(force) {
  const view = document.getElementById('quotesView');
  clearQuotePrint();
  // A live refresh must never wipe a quote someone is typing.
  if (quoteDraft && !force && view.querySelector('.quote-editor')) return;
  if (quotesError) {
    view.innerHTML = `<div class="quote-panel"><h3>Quotes can't load yet</h3>
      <p>Run <b>supabase/quotes.sql</b> in the Supabase SQL editor, then reload this page.</p>
      <p class="quote-hint">${escapeHtml(quotesError.message || quotesError)}</p></div>`;
    return;
  }
  if (quoteDraft) renderQuoteEditor(view); else renderQuoteList(view);
}

function renderQuoteList(view) {
  const rows = [...quotesCache].sort((a, b) => (b.quoteNo || '').localeCompare(a.quoteNo || ''));
  view.innerHTML = `
    <div class="projects-table-wrap"><table class="projects-table">
      <thead><tr><th>Quote no.</th><th>Client</th><th>Project</th><th>Total</th><th>Status</th><th>Date</th></tr></thead>
      <tbody>${rows.map(q => `
        <tr data-id="${escapeHtml(q.id)}" tabindex="0">
          <td><b>${escapeHtml(q.quoteNo)}</b></td><td>${escapeHtml(q.clientName)}</td><td>${escapeHtml(q.projectName)}</td>
          <td class="cell-num">${peso(calcQuote(q).total)}</td>
          <td><span class="quote-status quote-status-${escapeHtml(q.status)}">${escapeHtml(QUOTE_STATUSES.find(s => s.id === q.status)?.label || q.status)}</span></td>
          <td>${formatDate(q.quoteDate)}</td>
        </tr>`).join('') || '<tr><td colspan="6" class="empty-hint">No quotes yet</td></tr>'}</tbody>
    </table></div>`;
  view.querySelectorAll('tr[data-id]').forEach(tr => {
    tr.addEventListener('click', () => openQuote(tr.dataset.id));
    tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') openQuote(tr.dataset.id); });
  });
}

// What the client asked for on the website form, beside the quote being written.
function leadRequestHtml(lead) {
  const facts = [['Asked for', 'Scope'], ['Geotech', 'Geotech'], ['Drawings needed by', 'Drawings needed by']]
    .map(([label, key]) => [label, leadFact(lead, key)]).filter(([, v]) => v);
  if (!facts.length) return '';
  return `<div class="quote-note">${facts.map(([l, v]) => `${l}: <b>${escapeHtml(v)}</b>`).join('<br>')}
    ${isReviewRequest(lead) ? '<br>This is a review, so untick the scope items that don’t apply.' : ''}</div>`;
}

function renderQuoteEditor(view) {
  const q = quoteDraft;
  const text = (label, key, attrs = '') => `<label>${label}<input data-k="${key}" value="${escapeHtml(key.split('.').reduce((o, k) => o?.[k], q))}" ${attrs}></label>`;
  const num = (label, key, attrs = '') => text(label, key, `type="number" min="0" step="any" inputmode="decimal" ${attrs}`);
  const pct = (key, label) => `<span class="quote-pct"><input type="number" min="0" max="100" step="any" inputmode="decimal" aria-label="${escapeHtml(label)} percent" data-k="${key}" value="${escapeHtml(key.split('.').reduce((o, k) => o?.[k], q))}">%</span>`;
  const check = (key, on, label) => `<label class="quote-check"><input type="checkbox" data-k="${key}" ${on ? 'checked' : ''}> ${escapeHtml(label)}</label>`;

  view.innerHTML = `
  <div class="quote-editor">
    <div class="quote-bar">
      <button type="button" class="btn btn-outline btn-sm" data-act="back">&larr; Quotes</button>
      <strong>${escapeHtml(q.quoteNo || 'New quote')}</strong>
      <select data-k="status" aria-label="Status">${optionsHtml(QUOTE_STATUSES, q.status)}</select>
    </div>
    ${q.id && q.status !== 'draft' ? `<p class="quote-note">This quote is marked ${escapeHtml(q.status)}. If you change it, send the client the new copy.</p>` : ''}
    ${!quoteSettings ? '<p class="quote-note">No default rates saved yet. Enter them below, then choose "Save as defaults".</p>' : ''}
    <div class="quote-cols">
      <div class="quote-form">
        <section class="quote-panel"><h3>Client and project</h3>
          <label>Fill from a lead<select id="quoteLead"><option value="">Choose a lead</option>${leadsCache.map(l => `<option value="${escapeHtml(l.id)}" ${String(l.id) === String(q.leadId) ? 'selected' : ''}>${escapeHtml([l.name, l.company].filter(Boolean).join(', '))}</option>`).join('')}</select></label>
          ${leadRequestHtml(leadById(q.leadId))}
          <div class="quote-grid">
            ${text('Client', 'clientName')}${text('Attention', 'attention')}
            ${text('Project', 'projectName')}${text('Location', 'location')}
            ${text('Building description', 'description', 'placeholder="2-storey RC residence"')}${text('Quote date', 'quoteDate', 'type="date"')}
          </div>
        </section>
        <section class="quote-panel"><h3>Fee</h3>
          <div class="quote-grid">
            ${num('Floor area (sqm)', 'floorArea')}${num('Rate per sqm (₱)', 'rate')}
            ${num('Minimum fee (₱)', 'minFee')}${num('Printing, billed at cost (₱)', 'printing')}
          </div>
          <h4>Scope and share of the full fee</h4>
          ${q.scope.map((s, i) => `<div class="quote-row">${check(`scope.${i}.on`, s.on, s.label)}${pct(`scope.${i}.share`, s.label)}</div>`).join('')}
          ${check('scaleMinimum', q.scaleMinimum, 'Lower the minimum for partial scope')}
        </section>
        <section class="quote-panel"><h3>Payment schedule</h3>
          ${q.payments.map((m, i) => `<div class="quote-row"><input class="quote-grow" aria-label="Milestone ${i + 1}" data-k="payments.${i}.label" value="${escapeHtml(m.label)}">${pct(`payments.${i}.pct`, m.label)}</div>`).join('')}
        </section>
        <section class="quote-panel"><h3>Terms on the quote</h3>
          ${num('Valid for (days)', 'validityDays', 'step="1"')}
          <label>One per line<textarea data-k="terms" rows="9">${escapeHtml(q.terms)}</textarea></label>
        </section>
        <section class="quote-panel quote-private"><h3>Partner split <span>Not shown to the client</span></h3>
          <div class="quote-grid">
            ${num('Direct costs (₱)', 'directCosts')}${num('Software, fixed per project (₱)', 'split.softwareFee')}
          </div>
          <p class="quote-hint">Both come off the fee first. The percentages below share what is left.</p>
          ${QUOTE_ROLES.map(r => `<div class="quote-row"><span class="quote-grow">${r.label}</span>
            <select data-k="split.who.${r.id}" aria-label="${r.label}">${optionsHtml(Store.ASSIGNEES, q.split.who[r.id])}</select>${pct(`split.shares.${r.id}`, r.label)}</div>`).join('')}
        </section>
      </div>
      <aside class="quote-side">
        <div id="quoteSummary"></div>
        <button type="button" class="btn btn-primary btn-sm" data-act="save">Save quote</button>
        <button type="button" class="btn btn-outline btn-sm" data-act="print">Print or save PDF</button>
        ${q.id && q.status === 'accepted' ? '<button type="button" class="btn btn-outline btn-sm" data-act="project">Create project</button>' : ''}
        <button type="button" class="btn btn-outline btn-sm" data-act="defaults">Save as defaults</button>
        ${q.id && q.status === 'draft' ? '<button type="button" class="btn btn-outline btn-sm" data-act="delete">Delete draft</button>' : ''}
      </aside>
    </div>
  </div>`;

  renderQuoteSummary();
  const editor = view.querySelector('.quote-editor');
  editor.addEventListener('input', onQuoteInput);
  editor.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-act]');
    if (btn) quoteActions[btn.dataset.act](btn);
  });
  view.querySelector('#quoteLead').addEventListener('change', (e) => {
    const lead = leadById(e.target.value);
    quoteDraft = lead ? fillQuoteFromLead(quoteDraft, lead, leadById(quoteDraft.leadId)) : { ...quoteDraft, leadId: null };
    quoteDirty = true;
    renderQuotes(true);
  });
}

function onQuoteInput(e) {
  const key = e.target.dataset.k;
  if (!key) return;
  const path = key.split('.');
  const last = path.pop();
  const target = path.reduce((o, k) => o[k], quoteDraft);
  target[last] = e.target.type === 'checkbox' ? e.target.checked
    : e.target.type === 'number' ? (e.target.value === '' ? '' : Number(e.target.value))
    : e.target.value;
  quoteDirty = true;
  clearQuotePrint();
  renderQuoteSummary();
}

function renderQuoteSummary() {
  const q = quoteDraft;
  const c = calcQuote(q);
  const s = calcSplit(q, Store.ASSIGNEES);
  const label = (id) => id === 'software' ? 'Software' : QUOTE_ROLES.find(r => r.id === id).label;
  const line = (l, v, cls = '') => `<div class="quote-line ${cls}"><span>${l}</span><b>${v}</b></div>`;
  const warn = quoteProblems(q);
  document.getElementById('quoteSummary').innerHTML = `
    <div class="quote-total"><span>Total to client</span><b>${peso(c.total)}</b>
      <small>${c.minimumApplies ? 'Minimum fee applies' : `${n0(q.floorArea)} sqm, ${Math.round(c.covered * 100)}% scope`}</small></div>
    ${warn.length ? `<div class="quote-note">${warn.map(escapeHtml).join('<br>')}</div>` : ''}
    ${line('Professional fee', peso(c.fee))}${line('Printing', peso(q.printing))}
    <h4>Payments</h4>${c.payments.map(p => line(escapeHtml(p.label), peso(p.amount))).join('')}
    <h4>Partner split</h4>
    ${Store.ASSIGNEES.map(p => line(p, peso(s.totals[p]), 'quote-line-strong')).join('')}
    ${line(`Statika fund (${Math.round(s.fundPct * 100) / 100}%)`, peso(s.fund))}
    <details><summary>By role</summary>${s.lines.map(l => line(`${label(l.id)}, ${escapeHtml(l.who || '')}`, peso(l.amount))).join('')}</details>`;
}

function quoteProblems(q) {
  const out = [];
  const c = calcQuote(q);
  if (Math.abs(c.paymentPct - 100) > 0.001) out.push(`Payments add up to ${c.paymentPct}%, not 100%.`);
  const s = calcSplit(q, Store.ASSIGNEES);
  if (s.fundPct < -0.001) out.push('Partner shares add up to more than 100%.');
  if (s.base < 0) out.push('Direct costs and software are higher than the fee.');
  return out;
}

// ---- Actions ----
async function runQuoteAction(btn, fn) {
  btn.disabled = true;
  try { await fn(); } catch (err) { alert(`Could not finish: ${err.message || err}`); } finally { btn.disabled = false; }
}

function upsertQuote(q) {
  const i = quotesCache.findIndex(x => x.id === q.id);
  if (i === -1) quotesCache.push(q); else quotesCache[i] = q;
}

async function saveQuoteDraft() {
  const q = quoteDraft;
  if (!q.clientName.trim() || !q.projectName.trim()) throw new Error('add the client and project first.');
  if (!q.quoteDate) throw new Error('add the quote date first.');
  if (calcQuote(q).fee <= 0) throw new Error('the fee is ₱0. Check the area, rate and scope.');
  const problems = quoteProblems(q);
  if (problems.length) throw new Error(problems.join(' '));
  const oldStatus = quotesCache.find(x => x.id === q.id)?.status;
  let saved;
  if (q.id) {
    saved = await Store.updateQuote(q.id, q);
    if (!saved) throw new Error('this quote no longer exists.');
  } else {
    // Mar and Sam can save at the same time: the database rejects a repeated
    // number, so fetch the latest list and take the next one.
    for (let tries = 0; !saved; tries++) {
      try {
        saved = await Store.createQuote({ ...q, quoteNo: nextQuoteNo(quotesCache, q.quoteDate.slice(0, 4)) });
      } catch (err) {
        if (err.code !== '23505' || tries >= 3) throw err;
        quotesCache = await Store.listQuotes();
      }
    }
  }
  upsertQuote(saved);
  quoteDraft = JSON.parse(JSON.stringify(saved));
  quoteDirty = false;
  renderQuotes(true);
  if (saved.status !== oldStatus) await moveLeadWithQuote(saved);
}

async function moveLeadWithQuote(quote) {
  const lead = leadById(quote.leadId);
  const stage = lead && leadStageForQuote(quote, lead, quotesCache);
  if (!stage) return;
  try {
    upsertInCache('leads', await Store.moveLead(lead.id, stage));
  } catch (err) {
    alert(`The quote was saved, but its lead could not be moved: ${err.message || err}`);
  }
}

const quoteActions = {
  back: closeQuote,
  save: (btn) => runQuoteAction(btn, saveQuoteDraft),
  print: (btn) => runQuoteAction(btn, async () => {
    if (!quoteDraft.id || quoteDirty) await saveQuoteDraft(); // the printed copy always matches the record
    await printQuote(quoteDraft);
  }),
  defaults: (btn) => {
    if (!confirm('Use these rates and shares for new quotes? Existing quotes stay as they are.')) return;
    return runQuoteAction(btn, async () => {
      const q = quoteDraft;
      quoteSettings = await Store.saveQuoteSettings({
        rate: n0(q.rate), minFee: n0(q.minFee), scaleMinimum: q.scaleMinimum,
        scopeShares: Object.fromEntries(q.scope.map(s => [s.id, n0(s.share)])),
        paymentPcts: q.payments.map(p => n0(p.pct)),
        roleShares: q.split.shares, softwareFee: n0(q.split.softwareFee),
      });
      alert('Saved as defaults.');
    });
  },
  delete: (btn) => {
    if (!confirm(`Delete ${quoteDraft.quoteNo}? This cannot be undone.`)) return;
    return runQuoteAction(btn, async () => {
      await Store.deleteQuote(quoteDraft.id);
      quotesCache = quotesCache.filter(q => q.id !== quoteDraft.id);
      quoteDraft = null;
      quoteDirty = false;
      renderQuotes(true);
    });
  },
  project: (btn) => runQuoteAction(btn, async () => {
    const q = quoteDraft;
    if (quoteDirty) throw new Error('save the quote first.');
    if (projectsCache.some(p => p.projectId === q.quoteNo)) throw new Error('this quote already has a project.');
    const c = calcQuote(q);
    const project = await Store.createProject({
      projectId: q.quoteNo, projectName: q.projectName, clientName: q.clientName,
      principalOfRecord: q.split.who.sign, contractCost: c.fee, downpayment: c.payments[0]?.amount || 0,
      printingDeliveryCost: n0(q.printing), ...projectFieldsFromLead(leadById(q.leadId)),
    });
    upsertInCache('projects', project);
    alert(`Project ${q.quoteNo} was added to the Projects tab.`);
  }),
};

// ---- Client copy. Must never include the split, direct costs or scope shares. ----
function quotePrintHtml(q) {
  const c = calcQuote(q);
  const e = escapeHtml;
  const signer = PARTNER_FULL_NAMES[q.split.who.sign] || q.split.who.sign;
  const row = (k, v) => v ? `<div><dt>${k}</dt><dd>${e(v)}</dd></div>` : '';
  const signed = q.scope.find(s => s.id === 'signing')?.on;
  return `
    <header><img src="/assets/brand/statika-logo.svg" alt="Statika Engineering Services"><div>Quotation<br><b>${e(q.quoteNo)}</b></div></header>
    <dl class="qp-facts">
      ${row('Date', formatDate(q.quoteDate))}${row('Client', q.clientName)}${row('Attention', q.attention)}
      ${row('Project', q.projectName)}${row('Location', q.location)}${row('Building', q.description)}
      ${row('Floor area', q.floorArea ? `${n0(q.floorArea).toLocaleString('en-PH')} sqm` : '')}
    </dl>
    <p>Thank you for considering Statika Engineering Services. Below is our proposal for the structural engineering of this project, designed to NSCP 2015.</p>
    <h2>Scope of services</h2>
    <ul>${q.scope.filter(s => s.on).map(s => `<li>${e(s.label)}</li>`).join('')}</ul>
    ${signed ? '' : '<p>Signing and sealing are not included. The client’s engineer of record remains responsible for the design.</p>'}
    <h2>Professional fee</h2>
    <table class="qp-money">
      <tr><td>Structural engineering services</td><td>${formatCurrency(c.fee)}</td></tr>
      ${n0(q.printing) ? `<tr><td>Printing and delivery, at cost</td><td>${formatCurrency(q.printing)}</td></tr>` : ''}
      <tr class="qp-total"><td>Total</td><td>${formatCurrency(c.total)}</td></tr>
    </table>
    <h2>Payment schedule</h2>
    <table class="qp-money">${c.payments.filter(p => p.amount > 0).map(p => `<tr><td>${e(p.label)} (${n0(p.pct)}%)</td><td>${formatCurrency(p.amount)}</td></tr>`).join('')}</table>
    ${n0(q.printing) ? '<p>Percentages apply to the professional fee. Printing is billed on delivery.</p>' : ''}
    <h2>Terms</h2>
    <ol>${String(q.terms || '').split('\n').map(t => t.trim()).filter(Boolean).map(t => `<li>${e(t)}</li>`).join('')}
      <li>This quotation is valid for ${n0(q.validityDays)} days from the date above.</li></ol>
    <div class="qp-sign">
      <div><p>Prepared by:</p><i></i><b>${e(signer)}, RCE</b><span>Statika Engineering Services</span></div>
      <div><p>Accepted by:</p><i></i><b>${e(q.attention || q.clientName)}</b><span>Signature over printed name, and date</span></div>
    </div>`;
}

// A leftover copy must never print in place of a newer or different quote.
function clearQuotePrint() {
  document.getElementById('quotePrint').innerHTML = '';
}

async function printQuote(q) {
  const el = document.getElementById('quotePrint');
  el.innerHTML = quotePrintHtml(q);
  await el.querySelector('img').decode().catch(() => {}); // or the PDF can come out without the logo
  const title = document.title;
  document.title = `${q.quoteNo} ${q.projectName}`; // becomes the PDF's file name
  window.addEventListener('afterprint', () => { document.title = title; }, { once: true });
  window.print();
}
