import { computeBill, toCents, formatMoney, CURRENCIES, transferKey } from './split.js';
import * as store from './storage.js';
import * as native from './native.js';

const APP_NAME = 'Hatian';
const COLORS = ['#0F766E', '#C2410C', '#7C3AED', '#2563EB', '#DB2777', '#B45309', '#15803D', '#DC2626', '#4F46E5', '#0E7490'];
const $app = document.getElementById('app');
const $toast = document.getElementById('toast');
const $settings = document.getElementById('settings');

let state = { bills: [], recent: [], settings: { currency: 'PHP', myName: 'Me' } };
const ui = { extrasOpen: false, expanded: {}, lastRoute: '' };

// ---------- helpers ----------
const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);
const esc = (s) =>
  String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const money = (cents, b) => formatMoney(cents, b?.currency || state.settings.currency);
const centsToInput = (c) => (c ? String(c / 100) : '');
const initials = (name) =>
  (String(name || '?').trim().split(/\s+/).slice(0, 2).map((w) => w[0]).join('') || '?').toUpperCase();
const findBill = (id) => state.bills.find((b) => b.id === id);
const person = (b, id) => b.people.find((p) => p.id === id);
const dateLabel = (t) => new Date(t).toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
const billTitle = (b) => b.title?.trim() || `Split · ${dateLabel(b.createdAt)}`;

function avatar(p, size = '') {
  return `<span class="av ${size}" style="--c:${COLORS[p.color % COLORS.length]}" aria-hidden="true">${esc(initials(p.name))}</span>`;
}

const I = {
  back: '<svg viewBox="0 0 24 24"><path d="M15 5l-7 7 7 7"/></svg>',
  plus: '<svg viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></svg>',
  x: '<svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></svg>',
  trash: '<svg viewBox="0 0 24 24"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/></svg>',
  share: '<svg viewBox="0 0 24 24"><path d="M12 3v13M7 8l5-5 5 5M5 14v6h14v-6"/></svg>',
  check: '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
  gear: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3.2"/><path d="M19.4 15a1.7 1.7 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.8-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1.1-1.5 1.7 1.7 0 00-1.8.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.8 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1.1 1.7 1.7 0 00-.3-1.8l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.8.3H9a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5 1.7 1.7 0 001.8-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.8V9a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/></svg>',
  chev: '<svg viewBox="0 0 24 24"><path d="M9 6l6 6-6 6"/></svg>',
  arrow: '<svg viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
  receipt: '<svg viewBox="0 0 24 24"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6M9 16h3"/></svg>',
  warn: '<svg viewBox="0 0 24 24"><path d="M12 4l9 16H3zM12 10v4M12 17.5v.01"/></svg>',
};

function persist(b) {
  if (b) b.updatedAt = Date.now();
  store.save(state);
}

// ---------- toast with undo ----------
let toastTimer;
function toast(text, undo) {
  clearTimeout(toastTimer);
  $toast.innerHTML = `<span>${esc(text)}</span>${undo ? '<button type="button" data-undo>Undo</button>' : ''}`;
  $toast.classList.add('show');
  $toast.onclick = (e) => {
    if (e.target.closest('[data-undo]') && undo) {
      undo();
      hideToast();
    }
  };
  toastTimer = setTimeout(hideToast, undo ? 5000 : 2200);
}
function hideToast() {
  $toast.classList.remove('show');
}

// ---------- routing ----------
function route() {
  const parts = location.hash.replace(/^#\/?/, '').split('/');
  if (parts[0] === 'b' && parts[1] && findBill(parts[1])) {
    return { name: ['people', 'bill', 'settle'].includes(parts[2]) ? parts[2] : 'people', id: parts[1] };
  }
  return { name: 'home' };
}
function go(path, { replace = false } = {}) {
  const h = '#/' + path;
  if (replace) {
    history.replaceState(null, '', h);
    render();
  } else if (location.hash === h) render();
  else location.hash = h;
}

// ---------- actions ----------
function newBill() {
  const me = { id: uid(), name: state.settings.myName || 'Me', color: 0 };
  const b = {
    id: uid(),
    title: '',
    createdAt: Date.now(),
    updatedAt: Date.now(),
    currency: state.settings.currency,
    people: [me],
    mode: 'total',
    total: 0,
    totalSplit: 'equal',
    weights: {},
    exact: {},
    items: [],
    extras: { servicePct: 0, taxPct: 0, tipPct: 0, tipAmount: 0, tipMode: 'pct', discount: 0 },
    receiptTotal: 0,
    paidBy: me.id,
    multiPay: false,
    paid: {},
    settled: {},
  };
  state.bills.unshift(b);
  ui.extrasOpen = false;
  ui.expanded = {};
  persist(b);
  go(`b/${b.id}/people`);
}

function isEmpty(b) {
  return b.people.length <= 1 && !b.total && !b.items.some((i) => i.price);
}

function nextColor(b) {
  const used = new Set(b.people.map((p) => p.color));
  for (let i = 0; i < COLORS.length; i++) if (!used.has(i)) return i;
  return b.people.length % COLORS.length;
}

function addPerson(b, rawName) {
  const name = String(rawName || '').trim().slice(0, 40);
  if (!name) return false;
  if (b.people.some((p) => p.name.toLowerCase() === name.toLowerCase())) {
    toast(`${name} is already in this split`);
    return false;
  }
  b.people.push({ id: uid(), name, color: nextColor(b) });
  rememberName(name);
  native.tap();
  persist(b);
  return true;
}

function rememberName(name) {
  if (!name || name === state.settings.myName) return;
  state.recent = [name, ...state.recent.filter((n) => n.toLowerCase() !== name.toLowerCase())].slice(0, 16);
}

function snapshot(b) {
  return JSON.parse(JSON.stringify(b));
}
function restore(copy) {
  const i = state.bills.findIndex((x) => x.id === copy.id);
  if (i >= 0) state.bills[i] = copy;
  else state.bills.unshift(copy);
  persist();
  render();
}

const actions = {
  'new-bill': () => newBill(),
  'open-bill': (el) => {
    const b = findBill(el.dataset.id);
    ui.expanded = {};
    go(`b/${b.id}/${b.people.length >= 2 ? 'settle' : 'people'}`);
  },
  'delete-bill': (el, b) => {
    const target = b || findBill(el.dataset.id);
    const copy = snapshot(target);
    state.bills = state.bills.filter((x) => x.id !== target.id);
    persist();
    if (b) go('', { replace: true });
    else render();
    toast(`Deleted “${billTitle(copy)}”`, () => restore(copy));
  },
  home: () => go(''),
  'go-step': (el, b) => go(`b/${b.id}/${el.dataset.step}`),
  'add-person': (el, b) => {
    const input = $app.querySelector('#new-person');
    if (addPerson(b, input.value)) {
      render();
      $app.querySelector('#new-person')?.focus();
    } else input.focus();
  },
  'add-recent': (el, b) => {
    if (addPerson(b, el.dataset.name)) render();
  },
  'remove-person': (el, b) => {
    const copy = snapshot(b);
    const p = person(b, el.dataset.id);
    b.people = b.people.filter((x) => x.id !== p.id);
    b.items.forEach((it) => (it.people = it.people.filter((id) => id !== p.id)));
    if (b.paidBy === p.id) b.paidBy = b.people[0]?.id || null;
    persist(b);
    render();
    toast(`Removed ${p.name}`, () => restore(copy));
  },
  mode: (el, b) => {
    b.mode = el.dataset.mode;
    if (b.mode === 'items' && b.items.length === 0) b.items.push(newItem());
    native.tap();
    persist(b);
    render();
  },
  'total-split': (el, b) => {
    b.totalSplit = el.dataset.split;
    if (b.totalSplit === 'percent') {
      const even = Math.floor((100 / b.people.length) * 100) / 100;
      b.people.forEach((p, i) => (b.weights[p.id] = i === b.people.length - 1 ? Math.round((100 - even * (b.people.length - 1)) * 100) / 100 : even));
    } else if (b.totalSplit === 'shares') {
      b.people.forEach((p) => (b.weights[p.id] = 1));
    }
    native.tap();
    persist(b);
    render();
  },
  'add-item': (el, b) => {
    const it = newItem();
    b.items.push(it);
    persist(b);
    render();
    $app.querySelector(`[data-field="item-name"][data-id="${it.id}"]`)?.focus();
  },
  'remove-item': (el, b) => {
    const copy = snapshot(b);
    const it = b.items.find((x) => x.id === el.dataset.id);
    b.items = b.items.filter((x) => x !== it);
    persist(b);
    render();
    toast(`Removed ${it.name || 'item'}`, () => restore(copy));
  },
  'toggle-eater': (el, b) => {
    const it = b.items.find((x) => x.id === el.dataset.item);
    const pid = el.dataset.id;
    it.people = it.people.includes(pid) ? it.people.filter((x) => x !== pid) : [...it.people, pid];
    native.tap();
    persist(b);
    renderItem(b, it);
  },
  'toggle-all': (el, b) => {
    const it = b.items.find((x) => x.id === el.dataset.item);
    it.people = it.people.length === b.people.length ? [] : b.people.map((p) => p.id);
    native.tap();
    persist(b);
    renderItem(b, it);
  },
  'toggle-extras': () => {
    ui.extrasOpen = !ui.extrasOpen;
    render();
  },
  preset: (el, b) => {
    b.extras[el.dataset.key] = Number(el.dataset.value);
    if (el.dataset.key === 'tipPct') b.extras.tipAmount = 0;
    native.tap();
    persist(b);
    render();
  },
  'tip-mode': (el, b) => {
    b.extras.tipMode = el.dataset.mode;
    b.extras.tipPct = 0;
    b.extras.tipAmount = 0;
    persist(b);
    render();
  },
  'paid-by': (el, b) => {
    b.paidBy = el.dataset.id;
    b.multiPay = false;
    b.settled = {};
    native.tap();
    persist(b);
    render();
  },
  'multi-pay': (el, b) => {
    b.multiPay = !b.multiPay;
    b.settled = {};
    if (b.multiPay && !Object.values(b.paid).some(Boolean)) {
      const r = computeBill({ ...b, multiPay: false });
      b.paid = { [b.paidBy]: r.grandTotal };
    }
    persist(b);
    render();
  },
  'toggle-person': (el) => {
    ui.expanded[el.dataset.id] = !ui.expanded[el.dataset.id];
    render();
  },
  'mark-paid': (el, b) => {
    const k = el.dataset.key;
    b.settled[k] = !b.settled[k];
    native.tap(b.settled[k] ? 'Medium' : 'Light');
    persist(b);
    render();
    const r = computeBill(b);
    if (b.settled[k] && r.transfers.every((t) => b.settled[transferKey(t)])) toast('All settled. Nice!');
  },
  share: async (el, b) => {
    const res = await native.share({ title: billTitle(b), text: shareText(b) });
    if (res === 'copied') toast('Copied. Paste it in your group chat');
    else if (res === 'failed') toast('Could not share on this device');
  },
  done: () => go(''),
  settings: () => openSettings(),
};

function newItem() {
  return { id: uid(), name: '', price: 0, people: [] };
}

// ---------- input handling ----------
function onInput(e) {
  const el = e.target;
  const field = el.dataset.field;
  if (!field) return;
  if (field === 'new-person') return;
  const r = route();
  const b = r.id ? findBill(r.id) : null;
  if (!b) return;
  const id = el.dataset.id;
  switch (field) {
    case 'title':
      b.title = el.value.slice(0, 60);
      break;
    case 'person-name': {
      const p = person(b, id);
      p.name = el.value.slice(0, 40);
      const av = el.parentElement.querySelector('.av');
      if (av) av.textContent = initials(p.name);
      break;
    }
    case 'total':
      b.total = toCents(el.value);
      break;
    case 'exact':
      b.exact[id] = toCents(el.value);
      break;
    case 'weight':
      b.weights[id] = parseFloat(el.value) || 0;
      break;
    case 'item-name':
      b.items.find((x) => x.id === id).name = el.value.slice(0, 60);
      break;
    case 'item-price':
      b.items.find((x) => x.id === id).price = toCents(el.value);
      break;
    case 'extra': {
      const key = el.dataset.key;
      b.extras[key] = ['tipAmount', 'discount'].includes(key) ? toCents(el.value) : parseFloat(el.value) || 0;
      break;
    }
    case 'receipt':
      b.receiptTotal = toCents(el.value);
      break;
    case 'paid':
      b.paid[id] = toCents(el.value);
      b.settled = {};
      break;
    case 'currency':
      b.currency = el.value;
      render();
      break;
  }
  persist(b);
  live(b);
}

function onKey(e) {
  const el = e.target;
  if (e.key !== 'Enter') return;
  if (el.id === 'new-person') {
    e.preventDefault();
    actions['add-person'](el, findBill(route().id));
  } else if (el.dataset.field === 'item-price') {
    e.preventDefault();
    const b = findBill(route().id);
    const last = b.items[b.items.length - 1];
    if (last && last.id === el.dataset.id) actions['add-item'](el, b);
    else el.blur();
  } else if (el.tagName === 'INPUT') {
    el.blur();
  }
}

function onBlur(e) {
  const el = e.target;
  const b = route().id && findBill(route().id);
  if (!b) return;
  if (el.dataset.field === 'person-name') {
    const p = person(b, el.dataset.id);
    if (!p.name.trim()) {
      p.name = 'Friend';
      el.value = p.name;
    }
    rememberName(p.name.trim());
    persist(b);
  }
}

// ---------- rendering ----------
function render() {
  const r = route();
  const key = `${r.name}:${r.id || ''}`;
  const keepScroll = key === ui.lastRoute ? window.scrollY : 0;
  if (r.name === 'home') {
    const before = state.bills.length;
    state.bills = state.bills.filter((b) => !isEmpty(b));
    if (state.bills.length !== before) persist();
  }
  const b = r.id ? findBill(r.id) : null;
  if (b && r.name !== 'people' && b.people.length < 2) return go(`b/${b.id}/people`, { replace: true });
  $app.innerHTML = r.name === 'home' ? homeView() : billView(b, r.name);
  document.title = r.name === 'home' ? `${APP_NAME} · Split bills` : `${billTitle(b)} · ${APP_NAME}`;
  ui.lastRoute = key;
  window.scrollTo(0, keepScroll);
  if (b) live(b);
}

function homeView() {
  const list = state.bills
    .map((b) => {
      const r = computeBill(b);
      const done = r.transfers.filter((t) => b.settled[transferKey(t)]).length;
      const status =
        r.transfers.length === 0
          ? '<span class="chip muted">Nothing owed</span>'
          : done === r.transfers.length
            ? `<span class="chip ok">${I.check}Settled</span>`
            : `<span class="chip warn">${done}/${r.transfers.length} paid</span>`;
      return `<li class="bill-row">
        <button type="button" class="bill-open" data-action="open-bill" data-id="${b.id}">
          <span class="faces">${b.people.slice(0, 3).map((p) => avatar(p, "sm")).join("")}${b.people.length > 3 ? `<span class="av sm more">+${b.people.length - 3}</span>` : ""}</span>
          <span class="bill-meta"><strong>${esc(billTitle(b))}</strong><small>${dateLabel(b.createdAt)} · ${b.people.length} people</small></span>
          <span class="bill-amt"><strong>${money(r.grandTotal, b)}</strong>${status}</span>
        </button>
        <button type="button" class="icon-btn ghost" data-action="delete-bill" data-id="${b.id}" aria-label="Delete ${esc(billTitle(b))}">${I.trash}</button>
      </li>`;
    })
    .join('');

  return `<header class="topbar home-top">
      <div class="brand"><span class="logo" aria-hidden="true">${I.receipt}</span>${APP_NAME}</div>
      <button type="button" class="icon-btn" data-action="settings" aria-label="Settings">${I.gear}</button>
    </header>
    <main class="screen">
      ${
        state.bills.length
          ? `<h2 class="section-title">Your splits</h2><ul class="bill-list">${list}</ul>`
          : `<section class="hero">
              <div class="hero-art" aria-hidden="true">
                <span class="av lg" style="--c:${COLORS[0]}">A</span><span class="av lg" style="--c:${COLORS[1]}">B</span><span class="av lg" style="--c:${COLORS[2]}">C</span>
              </div>
              <h1>Split any bill in seconds</h1>
              <p>Add your group, enter the bill or each item, and see who owes whom. No sign-up, and everything stays on your phone.</p>
            </section>`
      }
      <section class="card soon">
        <strong>Coming soon</strong>
        <p>Scan a receipt to fill in the items, groups for trips and housemates, and GCash or Maya payment links.</p>
      </section>
    </main>
    <footer class="bottombar">
      <button type="button" class="btn primary block" data-action="new-bill">${I.plus}New split</button>
    </footer>`;
}

function stepper(b, active) {
  const steps = [
    ['people', 'People'],
    ['bill', 'Bill'],
    ['settle', 'Settle up'],
  ];
  const idx = steps.findIndex((s) => s[0] === active);
  return `<nav class="steps" aria-label="Steps">${steps
    .map(
      ([k, l], i) =>
        `<button type="button" class="step ${i === idx ? 'on' : ''} ${i < idx ? 'done' : ''}" data-action="go-step" data-step="${k}" ${k !== 'people' && b.people.length < 2 ? 'disabled' : ''} ${i === idx ? 'aria-current="step"' : ''}><span class="num">${i < idx ? I.check : i + 1}</span>${l}</button>`
    )
    .join('')}</nav>`;
}

function billView(b, step) {
  const body = step === 'people' ? peopleView(b) : step === 'bill' ? billStepView(b) : settleView(b);
  return `<header class="topbar">
      <button type="button" class="icon-btn" data-action="home" aria-label="Back to all splits">${I.back}</button>
      <input class="title-input" data-field="title" value="${esc(b.title)}" placeholder="${esc(billTitle({ ...b, title: '' }))}" aria-label="Name this split" maxlength="60" enterkeyhint="done">
    </header>
    ${stepper(b, step)}
    <main class="screen">${body}</main>
    <footer class="bottombar" data-live="footer"></footer>`;
}

function peopleView(b) {
  const inBill = new Set(b.people.map((p) => p.name.toLowerCase()));
  const recent = state.recent.filter((n) => !inBill.has(n.toLowerCase())).slice(0, 10);
  return `<h1 class="q">Who's splitting?</h1>
    <div class="add-row">
      <input id="new-person" data-field="new-person" placeholder="Add a name" autocomplete="off" autocapitalize="words" enterkeyhint="done" maxlength="40" ${b.people.length < 2 ? 'autofocus' : ''}>
      <button type="button" class="btn primary" data-action="add-person">Add</button>
    </div>
    ${
      recent.length
        ? `<div class="recent"><small>Recent</small><div class="chips">${recent
            .map((n) => `<button type="button" class="chip add" data-action="add-recent" data-name="${esc(n)}">${I.plus}${esc(n)}</button>`)
            .join('')}</div></div>`
        : ''
    }
    <ul class="people">
      ${b.people
        .map(
          (p) => `<li>${avatar(p)}<input data-field="person-name" data-id="${p.id}" value="${esc(p.name)}" aria-label="Name" maxlength="40" autocapitalize="words">
          ${b.people.length > 1 ? `<button type="button" class="icon-btn ghost" data-action="remove-person" data-id="${p.id}" aria-label="Remove ${esc(p.name)}">${I.x}</button>` : ''}</li>`
        )
        .join('')}
    </ul>
    ${b.people.length < 2 ? '<p class="hint">Add at least one more person to split with.</p>' : ''}`;
}

function segmented(options, current, action, attr) {
  return `<div class="seg" role="group">${options
    .map(([v, l]) => `<button type="button" data-action="${action}" data-${attr}="${v}" aria-pressed="${v === current}">${l}</button>`)
    .join('')}</div>`;
}

function moneyInput(attrs, value, cur, cls = '') {
  return `<label class="money ${cls}"><span>${esc(CURRENCIES[cur]?.symbol || '')}</span><input ${attrs} value="${esc(centsToInput(value))}" inputmode="decimal" placeholder="0.00" autocomplete="off"></label>`;
}

function billStepView(b) {
  const cur = b.currency;
  let main;
  if (b.mode === 'total') {
    const rows =
      b.totalSplit === 'equal'
        ? ''
        : `<ul class="split-rows">${b.people
            .map(
              (p) => `<li>${avatar(p, 'sm')}<span class="name">${esc(p.name)}</span>
              ${
                b.totalSplit === 'exact'
                  ? moneyInput(`data-field="exact" data-id="${p.id}" aria-label="${esc(p.name)} amount"`, b.exact[p.id], cur, 'sm')
                  : `<label class="unit sm"><input data-field="weight" data-id="${p.id}" value="${esc(b.weights[p.id] ?? '')}" inputmode="decimal" aria-label="${esc(p.name)} ${b.totalSplit}"><span>${b.totalSplit === 'percent' ? '%' : 'share'}</span></label>`
              }
              <span class="amt" data-live="pp-${p.id}"></span></li>`
            )
            .join('')}</ul>`;
    main = `<section class="card">
        <label class="field-label" for="total-input">Bill amount</label>
        <div class="big-money">
          <select data-field="currency" aria-label="Currency">${Object.keys(CURRENCIES)
            .map((c) => `<option value="${c}" ${c === cur ? 'selected' : ''}>${CURRENCIES[c].symbol} ${c}</option>`)
            .join('')}</select>
          <input id="total-input" data-field="total" value="${esc(centsToInput(b.total))}" inputmode="decimal" placeholder="0.00" autocomplete="off" ${b.total ? '' : 'autofocus'}>
        </div>
        <span class="field-label">Split it</span>
        ${segmented(
          [
            ['equal', 'Equally'],
            ['exact', 'Amounts'],
            ['percent', '%'],
            ['shares', 'Shares'],
          ],
          b.totalSplit,
          'total-split',
          'split'
        )}
        <div data-live="split-status" class="split-status"></div>
        ${rows}
      </section>`;
  } else {
    main = `<p class="hint">Tap faces to say who had each item. Tap several to share it.</p>
      <ul class="items">${b.items.map((it) => `<li class="card item" data-item-card="${it.id}">${itemInner(b, it)}</li>`).join('')}</ul>
      <button type="button" class="btn dashed block" data-action="add-item">${I.plus}Add item</button>
      <div class="items-sub" data-live="items-sub"></div>`;
  }

  return `${segmented(
    [
      ['total', 'One total'],
      ['items', 'By item'],
    ],
    b.mode,
    'mode',
    'mode'
  )}
    ${main}
    ${extrasView(b)}`;
}

function itemInner(b, it) {
  const all = it.people.length === b.people.length;
  return `<div class="item-top">
      <input class="item-name" data-field="item-name" data-id="${it.id}" value="${esc(it.name)}" placeholder="Item, e.g. Sisig" maxlength="60" autocapitalize="sentences" enterkeyhint="next">
      ${moneyInput(`data-field="item-price" data-id="${it.id}" aria-label="Price" enterkeyhint="next"`, it.price, b.currency, 'sm')}
      <button type="button" class="icon-btn ghost" data-action="remove-item" data-id="${it.id}" aria-label="Remove item">${I.x}</button>
    </div>
    <div class="eaters">
      <button type="button" class="eater all" data-action="toggle-all" data-item="${it.id}" aria-pressed="${all}">All</button>
      ${b.people
        .map(
          (p) =>
            `<button type="button" class="eater" data-action="toggle-eater" data-item="${it.id}" data-id="${p.id}" aria-pressed="${it.people.includes(p.id)}" aria-label="${esc(p.name)}">${avatar(p, 'sm')}<span>${esc(p.name.split(' ')[0])}</span></button>`
        )
        .join('')}
    </div>
    ${it.people.length === 0 && it.price ? '<small class="note warn-text">Not assigned yet, so everyone shares it</small>' : ''}
    ${it.people.length > 1 && it.price ? `<small class="note">${money(Math.round(it.price / it.people.length), b)} each</small>` : ''}`;
}

function renderItem(b, it) {
  const card = $app.querySelector(`[data-item-card="${it.id}"]`);
  if (card) card.innerHTML = itemInner(b, it);
  live(b);
}

function extrasView(b) {
  const ex = b.extras;
  const cur = b.currency;
  const sym = CURRENCIES[cur]?.symbol || '';
  const presets = (key, values, suffix = '%') =>
    values
      .map((v) => `<button type="button" class="chip ${Number(ex[key]) === v ? 'on' : ''}" data-action="preset" data-key="${key}" data-value="${v}">${v ? v + suffix : 'None'}</button>`)
      .join('');
  return `<section class="card extras ${ui.extrasOpen ? 'open' : ''}">
    <button type="button" class="extras-head" data-action="toggle-extras" aria-expanded="${ui.extrasOpen}">
      <span><strong>Service, tax, tip &amp; discount</strong><small data-live="extras-summary"></small></span>${I.chev}
    </button>
    ${
      ui.extrasOpen
        ? `<div class="extras-body">
      <div class="xrow"><span class="xl">Service charge</span><div class="chips">${presets('servicePct', [0, 10])}</div>
        <label class="unit sm"><input data-field="extra" data-key="servicePct" value="${esc(ex.servicePct || '')}" inputmode="decimal" placeholder="0" aria-label="Service charge percent"><span>%</span></label></div>
      <div class="xrow"><span class="xl">Tax<small>Leave at none if prices already include VAT</small></span><div class="chips">${presets('taxPct', [0, 12])}</div>
        <label class="unit sm"><input data-field="extra" data-key="taxPct" value="${esc(ex.taxPct || '')}" inputmode="decimal" placeholder="0" aria-label="Tax percent"><span>%</span></label></div>
      <div class="xrow"><span class="xl">Tip</span>
        <div class="seg mini">${['pct', 'amt'].map((m) => `<button type="button" data-action="tip-mode" data-mode="${m}" aria-pressed="${(ex.tipMode || 'pct') === m}">${m === 'pct' ? '%' : sym}</button>`).join('')}</div>
        ${
          (ex.tipMode || 'pct') === 'pct'
            ? `<label class="unit sm"><input data-field="extra" data-key="tipPct" value="${esc(ex.tipPct || '')}" inputmode="decimal" placeholder="0" aria-label="Tip percent"><span>%</span></label>`
            : moneyInput('data-field="extra" data-key="tipAmount" aria-label="Tip amount"', ex.tipAmount, cur, 'sm')
        }</div>
      <div class="xrow"><span class="xl">Discount</span>${moneyInput('data-field="extra" data-key="discount" aria-label="Discount amount"', ex.discount, cur, 'sm')}</div>
      <div class="xrow receipt"><span class="xl">Receipt total<small>Optional. We'll check it adds up</small></span>${moneyInput('data-field="receipt" aria-label="Receipt total"', b.receiptTotal, cur, 'sm')}</div>
      <div data-live="receipt-check"></div>
    </div>`
        : ''
    }
  </section>`;
}

function settleView(b) {
  const multi = b.multiPay;
  return `<section class="card total-card" data-live="total-card"></section>
    <div data-live="warnings"></div>
    <section>
      <h2 class="section-title">Who paid?</h2>
      <div class="chips payers">
        ${b.people
          .map((p) => `<button type="button" class="chip person ${!multi && b.paidBy === p.id ? 'on' : ''}" data-action="paid-by" data-id="${p.id}" aria-pressed="${!multi && b.paidBy === p.id}">${avatar(p, 'xs')}${esc(p.name)}</button>`)
          .join('')}
        <button type="button" class="chip ${multi ? 'on' : ''}" data-action="multi-pay" aria-pressed="${multi}">Several people</button>
      </div>
      ${
        multi
          ? `<ul class="split-rows paid-rows">${b.people
              .map((p) => `<li>${avatar(p, 'sm')}<span class="name">${esc(p.name)} paid</span>${moneyInput(`data-field="paid" data-id="${p.id}" aria-label="${esc(p.name)} paid"`, b.paid[p.id], b.currency, 'sm')}</li>`)
              .join('')}</ul><div data-live="paid-status" class="split-status"></div>`
          : ''
      }
    </section>
    <section>
      <h2 class="section-title">Settle up</h2>
      <div data-live="transfers"></div>
    </section>
    <section>
      <h2 class="section-title">Everyone's share</h2>
      <ul class="shares" data-live="shares"></ul>
    </section>
    <button type="button" class="btn text danger" data-action="delete-bill">${I.trash}Delete this split</button>`;
}

// Parts of the screen that change while typing (never contain inputs).
function live(b) {
  const r = computeBill(b);
  const step = route().name;
  const parts = {};
  const m = (c) => money(c, b);

  if (step === 'people') {
    const n = b.people.length;
    parts.footer = `<div class="foot-info"><strong>${n} ${n === 1 ? 'person' : 'people'}</strong><small>${n < 2 ? 'Add someone to continue' : 'Ready to enter the bill'}</small></div>
      <button type="button" class="btn primary" data-action="go-step" data-step="bill" ${n < 2 ? 'disabled' : ''}>Next${I.arrow}</button>`;
  }

  if (step === 'bill') {
    parts.footer = `<div class="foot-info"><small>Total</small><strong>${m(r.grandTotal)}</strong></div>
      <button type="button" class="btn primary" data-action="go-step" data-step="settle" ${r.grandTotal ? '' : 'disabled'}>See who owes${I.arrow}</button>`;
    if (b.mode === 'total') {
      const s = b.totalSplit;
      if (s === 'equal') {
        parts['split-status'] = b.total ? `<span class="ok-text">${m(r.perPerson[0]?.total || 0)} each${r.grandTotal !== r.subtotal ? ' incl. extras' : ''}</span>` : '';
      } else if (s === 'exact') {
        const sum = b.people.reduce((a, p) => a + (b.exact[p.id] || 0), 0);
        const left = b.total - sum;
        parts['split-status'] = !b.total
          ? '<span class="muted">Enter the bill amount first</span>'
          : left === 0
            ? `<span class="ok-text">${I.check}Adds up</span>`
            : `<span class="warn-text">${left > 0 ? `${m(left)} left to assign` : `${m(-left)} too much`}</span>`;
      } else if (s === 'percent') {
        const sum = b.people.reduce((a, p) => a + (parseFloat(b.weights[p.id]) || 0), 0);
        const left = Math.round((100 - sum) * 100) / 100;
        parts['split-status'] =
          left === 0 ? `<span class="ok-text">${I.check}Adds up to 100%</span>` : `<span class="warn-text">${left > 0 ? `${left}% left` : `${-left}% too much`}</span>`;
      } else {
        parts['split-status'] = '<span class="muted">E.g. give 2 shares to someone who ate twice as much</span>';
      }
      r.perPerson.forEach((p) => (parts[`pp-${p.id}`] = s === 'exact' ? (p.extras ? `+${m(p.extras)}` : '') : m(p.total)));
    } else {
      const named = b.items.filter((i) => i.price).length;
      parts['items-sub'] = named ? `<span>${named} item${named > 1 ? 's' : ''}</span><strong>Subtotal ${m(r.subtotal)}</strong>` : '';
    }
    const ex = b.extras;
    const bits = [];
    if (ex.servicePct) bits.push(`Service ${ex.servicePct}%`);
    if (ex.taxPct) bits.push(`Tax ${ex.taxPct}%`);
    if (ex.tipPct) bits.push(`Tip ${ex.tipPct}%`);
    if (ex.tipAmount) bits.push(`Tip ${m(ex.tipAmount)}`);
    if (ex.discount) bits.push(`Discount ${m(ex.discount)}`);
    parts['extras-summary'] = bits.length ? bits.join(' · ') : 'None added';
    parts['receipt-check'] = !b.receiptTotal
      ? ''
      : r.receiptDiff === 0
        ? `<p class="check ok-text">${I.check}Matches the receipt</p>`
        : `<p class="check warn-text">${I.warn}${r.receiptDiff > 0 ? `${m(r.receiptDiff)} less than the receipt. Missing an item or charge?` : `${m(-r.receiptDiff)} more than the receipt`}</p>`;
  }

  if (step === 'settle') {
    const rows = [
      ['Subtotal', r.subtotal],
      [`Service ${b.extras.servicePct || ''}%`, r.service],
      [`Tax ${b.extras.taxPct || ''}%`, r.tax],
      ['Tip', r.tip],
      ['Discount', -r.discount],
    ].filter(([, v], i) => i === 0 || v);
    parts['total-card'] = `<small>Total</small><div class="grand">${m(r.grandTotal)}</div>
      ${rows.length > 1 ? `<dl>${rows.map(([k, v]) => `<div><dt>${k}</dt><dd>${m(v)}</dd></div>`).join('')}</dl>` : ''}`;
    parts.warnings = r.warnings
      .filter((w) => w.code !== 'paid-mismatch')
      .map((w) => `<p class="banner">${I.warn}<span>${esc(w.text)}${w.diff ? ` (${m(Math.abs(w.diff))})` : ''}. <button type="button" class="link" data-action="go-step" data-step="bill">Fix</button></span></p>`)
      .join('');
    if (b.multiPay) {
      const paidSum = b.people.reduce((a, p) => a + (b.paid[p.id] || 0), 0);
      const left = r.grandTotal - paidSum;
      parts['paid-status'] =
        left === 0
          ? `<span class="ok-text">${I.check}Payments match the total</span>`
          : `<span class="warn-text">${left > 0 ? `${m(left)} still unpaid` : `${m(-left)} more than the total`}</span>`;
    }
    const done = r.transfers.filter((t) => b.settled[transferKey(t)]).length;
    parts.transfers = !r.transfers.length
      ? '<p class="empty">Nobody owes anything.</p>'
      : `<ul class="transfers">${r.transfers
          .map((t) => {
            const from = person(b, t.from);
            const to = person(b, t.to);
            const k = transferKey(t);
            const paid = !!b.settled[k];
            return `<li class="${paid ? 'paid' : ''}">
              <span class="pair">${avatar(from, 'sm')}<span class="arrow">${I.arrow}</span>${avatar(to, 'sm')}</span>
              <span class="who"><span class="line"><strong>${esc(from.name)}</strong> pays ${esc(to.name)}</span><b>${m(t.amount)}</b></span>
              <button type="button" class="btn small ${paid ? 'ok' : 'outline'}" data-action="mark-paid" data-key="${k}" aria-pressed="${paid}">${paid ? I.check + 'Paid' : 'Mark paid'}</button>
            </li>`;
          })
          .join('')}</ul>
        <div class="progress" role="progressbar" aria-valuemin="0" aria-valuemax="${r.transfers.length}" aria-valuenow="${done}"><span style="width:${(done / r.transfers.length) * 100}%"></span></div>
        <small class="muted">${done === r.transfers.length ? 'All settled' : `${done} of ${r.transfers.length} paid`}</small>`;
    parts.shares = r.perPerson
      .map((p) => {
        const pp = person(b, p.id);
        const open = !!ui.expanded[p.id];
        const detail = [];
        if (b.mode === 'items') p.items.forEach((it) => detail.push([`${it.name}${it.sharedWith > 1 ? ` (shared by ${it.sharedWith})` : ''}`, it.amount]));
        else detail.push(['Share of bill', p.subtotal]);
        if (p.extras) detail.push([p.extras > 0 ? 'Service, tax & tip' : 'Discount', p.extras]);
        if (p.paid) detail.push(['Paid at the counter', -p.paid]);
        return `<li class="card share ${open ? 'open' : ''}">
          <button type="button" data-action="toggle-person" data-id="${p.id}" aria-expanded="${open}">
            ${avatar(pp)}<span class="name"><strong>${esc(p.name)}</strong><small>${p.paid ? `Paid ${m(p.paid)}` : b.mode === 'items' ? `${p.items.length} item${p.items.length === 1 ? '' : 's'}` : ''}</small></span>
            <span class="amt">${m(p.total)}</span>${I.chev}
          </button>
          ${open ? `<dl>${detail.map(([k, v]) => `<div><dt>${esc(k)}</dt><dd>${m(v)}</dd></div>`).join('')}</dl>` : ''}
        </li>`;
      })
      .join('');
    parts.footer = `<button type="button" class="btn outline" data-action="done">Done</button>
      <button type="button" class="btn primary grow" data-action="share">${I.share}Share with group</button>`;
  }

  for (const el of $app.querySelectorAll('[data-live]')) {
    const html = parts[el.dataset.live];
    if (html !== undefined && el.innerHTML !== html) el.innerHTML = html;
  }
}

function shareText(b) {
  const r = computeBill(b);
  const m = (c) => money(c, b);
  const width = Math.max(...b.people.map((p) => p.name.length));
  const lines = [`${billTitle(b)}: ${m(r.grandTotal)}`];
  const payers = r.perPerson.filter((p) => p.paid);
  if (payers.length) lines.push(`Paid by ${payers.map((p) => (payers.length > 1 ? `${p.name} (${m(p.paid)})` : p.name)).join(', ')}`);
  lines.push('');
  r.perPerson.forEach((p) => lines.push(`${p.name.padEnd(width)}  ${m(p.total)}`));
  if (r.transfers.length) {
    lines.push('', 'To settle up:');
    r.transfers.forEach((t) => {
      const done = b.settled[transferKey(t)] ? ' ✓ paid' : '';
      lines.push(`• ${person(b, t.from).name} → ${person(b, t.to).name}: ${m(t.amount)}${done}`);
    });
  }
  lines.push('', `Split with ${APP_NAME}`);
  return lines.join('\n');
}

// ---------- settings ----------
function openSettings() {
  $settings.innerHTML = `<form method="dialog" class="sheet">
    <h2>Settings</h2>
    <label class="field-label" for="s-name">Your name</label>
    <input id="s-name" value="${esc(state.settings.myName)}" maxlength="40" autocapitalize="words">
    <label class="field-label" for="s-cur">Default currency</label>
    <select id="s-cur">${Object.keys(CURRENCIES).map((c) => `<option value="${c}" ${c === state.settings.currency ? 'selected' : ''}>${CURRENCIES[c].symbol} ${c}</option>`).join('')}</select>
    <p class="muted small">Your splits are saved only on this device. Nothing is uploaded.</p>
    <div class="sheet-actions">
      <button type="button" class="btn text danger" id="s-clear">Delete all splits</button>
      <button class="btn primary" value="save">Save</button>
    </div>
  </form>`;
  $settings.querySelector('#s-clear').onclick = () => {
    const copy = JSON.parse(JSON.stringify(state.bills));
    state.bills = [];
    persist();
    $settings.close();
    render();
    toast('Deleted all splits', () => {
      state.bills = copy;
      persist();
      render();
    });
  };
  $settings.onclose = () => {
    if ($settings.returnValue !== 'save') return;
    state.settings.myName = $settings.querySelector('#s-name').value.trim() || 'Me';
    state.settings.currency = $settings.querySelector('#s-cur').value;
    persist();
    render();
  };
  $settings.returnValue = '';
  $settings.showModal();
}
$settings.addEventListener('click', (e) => {
  if (e.target === $settings) $settings.close();
});

// ---------- wiring ----------
$app.addEventListener('click', (e) => {
  const el = e.target.closest('[data-action]');
  if (!el || el.disabled) return;
  const b = route().id ? findBill(route().id) : null;
  actions[el.dataset.action]?.(el, b);
});
$app.addEventListener('input', onInput);
$app.addEventListener('change', (e) => e.target.tagName === 'SELECT' && onInput(e));
$app.addEventListener('keydown', onKey);
$app.addEventListener('focusout', onBlur);
$app.addEventListener('focusin', (e) => {
  if (e.target.matches('input[inputmode="decimal"]')) setTimeout(() => e.target.select(), 0);
});
window.addEventListener('hashchange', render);

native.onBackButton(() => {
  if ($settings.open) return $settings.close();
  if (route().name === 'home') native.exitApp();
  else history.back();
});

(async function start() {
  const saved = await store.load();
  if (saved) state = { ...state, ...saved, settings: { ...state.settings, ...(saved.settings || {}) } };
  render();
  if ('serviceWorker' in navigator && !native.isNative() && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
})();
