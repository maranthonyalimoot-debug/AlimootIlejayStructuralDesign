import { computeBill, groupBalances, byCategory, toCents, formatMoney, CURRENCIES, transferKey } from './split.js';
import * as store from './storage.js';
import * as native from './native.js';

const APP_NAME = 'Hatian';
const CATEGORIES = [
  ['food', 'Food & drinks', '#C2410C'],
  ['transport', 'Transport', '#2563EB'],
  ['lodging', 'Lodging', '#7C3AED'],
  ['groceries', 'Groceries', '#15803D'],
  ['bills', 'Bills & utilities', '#B45309'],
  ['fun', 'Activities', '#DB2777'],
  ['shopping', 'Shopping', '#0E7490'],
  ['other', 'Other', '#5D6A64'],
];
const cat = (k) => CATEGORIES.find((c) => c[0] === k) || CATEGORIES[CATEGORIES.length - 1];
const COLORS = ['#0F766E', '#C2410C', '#7C3AED', '#2563EB', '#DB2777', '#B45309', '#15803D', '#DC2626', '#4F46E5', '#0E7490'];
const $app = document.getElementById('app');
const $toast = document.getElementById('toast');
const $settings = document.getElementById('settings');

let state = { bills: [], groups: [], recent: [], settings: { currency: 'PHP', myName: 'Me' } };
const ui = { extrasOpen: false, expanded: {}, lastRoute: '', search: false, query: '' };

// ---------- helpers ----------
const uid = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);
const esc = (s) =>
  String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const money = (cents, b) => formatMoney(cents, b?.currency || state.settings.currency);
const centsToInput = (c) => (c ? String(c / 100) : '');
const initials = (name) =>
  (String(name || '?').trim().split(/\s+/).slice(0, 2).map((w) => w[0]).join('') || '?').toUpperCase();
const findBill = (id) => state.bills.find((b) => b.id === id);
const findGroup = (id) => state.groups.find((g) => g.id === id);
const groupBills = (g) => state.bills.filter((b) => b.groupId === g.id);
const groupOf = (b) => (b?.groupId ? findGroup(b.groupId) : null);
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
  people: '<svg viewBox="0 0 24 24"><circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-5.5 6-5.5s6 2.2 6 5.5M16 4.8a3.2 3.2 0 010 6.4M18 14.8c1.9.7 3 2.6 3 5.2"/></svg>',
  camera: '<svg viewBox="0 0 24 24"><path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="3.5"/></svg>',
  bell: '<svg viewBox="0 0 24 24"><path d="M6 16V11a6 6 0 0112 0v5l2 2H4zM10 20.5a2 2 0 004 0"/></svg>',
  search: '<svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/></svg>',
  archive: '<svg viewBox="0 0 24 24"><path d="M3 5h18v4H3zM5 9v10h14V9M10 13h4"/></svg>',
  qr: '<svg viewBox="0 0 24 24"><path d="M4 4h6v6H4zM14 4h6v6h-6zM4 14h6v6H4zM14 14h2v2h-2zM18 14h2M14 18h2v2M18 18h2v2h-2z"/></svg>',
  copy: '<svg viewBox="0 0 24 24"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V5a1 1 0 00-1-1H5a1 1 0 00-1 1v10a1 1 0 001 1h3"/></svg>',
  receipt: '<svg viewBox="0 0 24 24"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6M9 16h3"/></svg>',
  warn: '<svg viewBox="0 0 24 24"><path d="M12 4l9 16H3zM12 10v4M12 17.5v.01"/></svg>',
};

const isMe = (p) => !!p && (p.me || p.name === state.settings.myName);
const pay = () => state.settings.pay || {};
function payInfo() {
  const p = pay();
  return [p.gcash && `GCash ${p.gcash}`, p.maya && `Maya ${p.maya}`, p.other].filter(Boolean).join(' · ');
}
function rateFor(g, b) {
  return !g || b.currency === g.currency ? 1 : Number(b.rate) || 0;
}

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

// ---------- progress overlay ----------
const $busy = document.createElement('div');
$busy.className = 'busy';
$busy.setAttribute('role', 'status');
$busy.setAttribute('aria-live', 'polite');
document.body.append($busy);
function showProgress(fraction, label) {
  $busy.innerHTML = `<div class="busy-card"><strong>${esc(label)}</strong><div class="progress"><span style="width:${Math.round(fraction * 100)}%"></span></div><small>Your photo stays on this phone.</small></div>`;
  $busy.classList.add('show');
}
function hideProgress() {
  $busy.classList.remove('show');
}

// ---------- routing ----------
function route() {
  const parts = location.hash.replace(/^#\/?/, '').split('/');
  if (parts[0] === 'b' && parts[1] && findBill(parts[1])) {
    return { name: ['people', 'bill', 'settle'].includes(parts[2]) ? parts[2] : 'people', id: parts[1] };
  }
  if (parts[0] === 'g' && parts[1] && findGroup(parts[1])) return { name: 'group', gid: parts[1] };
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
function newBill(group = null) {
  const me = { id: uid(), name: state.settings.myName || 'Me', color: 0, me: true };
  const people = group ? group.people.map((p) => ({ ...p })) : [me];
  const payer = people.find((p) => p.me) || people[0];
  const b = {
    id: uid(),
    title: '',
    createdAt: Date.now(),
    updatedAt: Date.now(),
    groupId: group?.id || null,
    currency: group?.currency || state.settings.currency,
    people,
    mode: 'total',
    total: 0,
    totalSplit: 'equal',
    weights: {},
    exact: {},
    items: [],
    extras: { servicePct: 0, taxPct: 0, tipPct: 0, tipAmount: 0, tipMode: 'pct', discount: 0 },
    receiptTotal: 0,
    paidBy: payer.id,
    multiPay: false,
    paid: {},
    settled: {},
  };
  state.bills.unshift(b);
  ui.extrasOpen = false;
  ui.expanded = {};
  persist(b);
  go(`b/${b.id}/${group && people.length >= 2 ? 'bill' : 'people'}`);
}

function newGroup() {
  const g = {
    id: uid(),
    name: '',
    createdAt: Date.now(),
    currency: state.settings.currency,
    people: [{ id: uid(), name: state.settings.myName || 'Me', color: 0, me: true }],
    payments: [],
  };
  state.groups.unshift(g);
  persist();
  go(`g/${g.id}`);
  setTimeout(() => $app.querySelector('#group-name')?.focus(), 50);
}

const groupTitle = (g) => g.name?.trim() || 'New group';

/** Keep a person's name the same in a group and all of its expenses. */
function renameEverywhere(groupId, pid, name) {
  const g = findGroup(groupId);
  if (!g) return;
  for (const p of g.people) if (p.id === pid) p.name = name;
  for (const b of groupBills(g)) for (const p of b.people) if (p.id === pid) p.name = name;
}

function isEmpty(b) {
  return (b.groupId || b.people.length <= 1) && !b.total && !b.items.some((i) => i.price);
}

function nextColor(list) {
  const used = new Set(list.map((p) => p.color));
  for (let i = 0; i < COLORS.length; i++) if (!used.has(i)) return i;
  return list.length % COLORS.length;
}

function addPerson(b, rawName) {
  const name = String(rawName || '').trim().slice(0, 40);
  if (!name) return false;
  if (b.people.some((p) => p.name.toLowerCase() === name.toLowerCase())) {
    toast(`${name} is already in this split`);
    return false;
  }
  const g = groupOf(b);
  const existing = g?.people.find((p) => p.name.toLowerCase() === name.toLowerCase());
  if (existing) b.people.push({ ...existing });
  else {
    const np = { id: uid(), name, color: nextColor(g ? g.people : b.people) };
    b.people.push(np);
    if (g) g.people.push({ ...np });
  }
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
  'new-group': () => newGroup(),
  category: (el, b) => {
    b.category = b.category === el.dataset.cat ? '' : el.dataset.cat;
    native.tap();
    persist(b);
    render();
  },
  'toggle-search': () => {
    ui.search = !ui.search;
    ui.query = '';
    render();
    if (ui.search) $app.querySelector('#search')?.focus();
  },
  'archive-group': () => {
    const g = findGroup(route().gid);
    g.archived = !g.archived;
    persist();
    if (g.archived) {
      go('');
      toast(`Archived “${groupTitle(g)}”`, () => {
        g.archived = false;
        persist();
        render();
      });
    } else render();
  },
  'move-to-group': (el, b) => openMoveSheet(b),
  remind: async (el) => {
    const r = route();
    const b = r.id ? findBill(r.id) : null;
    const g = r.gid ? findGroup(r.gid) : null;
    const list = (g || b).people;
    const nm = (id) => list.find((p) => p.id === id)?.name || '';
    const to = list.find((p) => p.id === el.dataset.to);
    const amount = money(Number(el.dataset.amount), g || b);
    const what = g ? groupTitle(g) : billTitle(b);
    const how = isMe(to) && payInfo() ? ` You can send it via ${payInfo()}.` : '';
    const text = `Hi ${nm(el.dataset.from)}! Friendly reminder for ${what}: ${amount} to ${to.name}.${how} Thank you!`;
    const res = await native.share({ title: 'Reminder', text });
    if (res === 'copied') toast('Reminder copied. Paste it in a chat');
  },
  'show-qr': () => openQr(),
  'copy-pay': async () => {
    if (await native.copy(payInfo())) toast('Payment details copied');
  },
  'open-group': (el) => {
    ui.membersOpen = false;
    go(`g/${el.dataset.id}`);
  },
  'group-bill': () => newBill(findGroup(route().gid)),
  'add-member': () => {
    const g = findGroup(route().gid);
    const input = $app.querySelector('#new-member');
    const name = input.value.trim().slice(0, 40);
    if (!name) return input.focus();
    if (g.people.some((p) => p.name.toLowerCase() === name.toLowerCase())) {
      toast(`${name} is already in this group`);
      return input.focus();
    }
    g.people.push({ id: uid(), name, color: nextColor(g.people) });
    rememberName(name);
    native.tap();
    persist();
    render();
    $app.querySelector('#new-member')?.focus();
  },
  'add-member-recent': (el) => {
    const g = findGroup(route().gid);
    g.people.push({ id: uid(), name: el.dataset.name, color: nextColor(g.people) });
    native.tap();
    persist();
    render();
  },
  'remove-member': (el) => {
    const g = findGroup(route().gid);
    const p = g.people.find((x) => x.id === el.dataset.id);
    if (groupBills(g).some((b) => b.people.some((x) => x.id === p.id)) || g.payments.some((x) => x.from === p.id || x.to === p.id)) {
      return toast(`${p.name} is in an expense, so they can't be removed`);
    }
    const before = g.people.slice();
    g.people = g.people.filter((x) => x !== p);
    persist();
    render();
    toast(`Removed ${p.name}`, () => {
      g.people = before;
      persist();
      render();
    });
  },
  'record-payment': (el) => {
    const g = findGroup(route().gid);
    const pay = { id: uid(), from: el.dataset.from, to: el.dataset.to, amount: Number(el.dataset.amount), at: Date.now() };
    g.payments.push(pay);
    native.tap('Medium');
    persist();
    render();
    const name = (id) => g.people.find((p) => p.id === id)?.name;
    const left = groupBalances(g, groupBills(g)).transfers.length;
    toast(left ? `Recorded: ${name(pay.from)} paid ${name(pay.to)}` : 'Everyone is settled up', () => {
      g.payments = g.payments.filter((x) => x !== pay);
      persist();
      render();
    });
  },
  'other-payment': () => openPaymentSheet(findGroup(route().gid)),
  'delete-payment': (el) => {
    const g = findGroup(route().gid);
    const before = g.payments.slice();
    g.payments = g.payments.filter((x) => x.id !== el.dataset.id);
    persist();
    render();
    toast('Payment removed', () => {
      g.payments = before;
      persist();
      render();
    });
  },
  'delete-group': () => {
    const g = findGroup(route().gid);
    const gCopy = JSON.parse(JSON.stringify(g));
    const bCopy = JSON.parse(JSON.stringify(groupBills(g)));
    state.groups = state.groups.filter((x) => x.id !== g.id);
    state.bills = state.bills.filter((b) => b.groupId !== g.id);
    persist();
    go('', { replace: true });
    toast(`Deleted “${groupTitle(gCopy)}”`, () => {
      state.groups.unshift(gCopy);
      state.bills.push(...bCopy);
      persist();
      render();
    });
  },
  'share-group': async () => {
    const g = findGroup(route().gid);
    const res = await native.share({ title: groupTitle(g), text: groupShareText(g) });
    if (res === 'copied') toast('Copied. Paste it in your group chat');
    else if (res === 'failed') toast('Could not share on this device');
  },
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
    if (b) go(b.groupId ? `g/${b.groupId}` : '', { replace: true });
    else render();
    toast(`Deleted “${billTitle(copy)}”`, () => restore(copy));
  },
  home: () => go(''),
  back: (el, b) => go(b?.groupId && findGroup(b.groupId) ? `g/${b.groupId}` : ''),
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
  done: (el, b) => go(b?.groupId && findGroup(b.groupId) ? `g/${b.groupId}` : ''),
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
  if (field === 'new-person' || field === 'new-member') return;
  if (field === 'search') {
    ui.query = el.value;
    const box = $app.querySelector('#search-results');
    if (box) box.innerHTML = searchResults(ui.query);
    return;
  }
  if (field === 'group-name' || field === 'member-name') {
    const g = findGroup(route().gid);
    if (!g) return;
    if (field === 'group-name') g.name = el.value.slice(0, 60);
    else {
      renameEverywhere(g.id, el.dataset.id, el.value.slice(0, 40));
      const av = el.parentElement.querySelector('.av');
      if (av) av.textContent = initials(el.value);
    }
    persist();
    return;
  }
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
      if (b.groupId) renameEverywhere(b.groupId, p.id, p.name);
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
    case 'rate':
      b.rate = parseFloat(String(el.value).replace(/,/g, '')) || 0;
      break;
    case 'note':
      b.note = el.value.slice(0, 200);
      break;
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
  if (e.key === 'Escape' && el.id === 'search') return actions['toggle-search']();
  if (e.key !== 'Enter') return;
  if (el.id === 'new-member') {
    e.preventDefault();
    actions['add-member']();
  } else if (el.id === 'group-name') {
    e.preventDefault();
    $app.querySelector('#new-member')?.focus() || el.blur();
  } else if (el.id === 'new-person') {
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
  if (el.dataset.field === 'member-name' && !el.value.trim()) {
    el.value = 'Friend';
    renameEverywhere(route().gid, el.dataset.id, 'Friend');
    persist();
  }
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
  const keepScroll = (r.name === 'group' ? `group:${r.gid}` : key) === ui.lastRoute ? window.scrollY : 0;
  if (r.name === 'group') {
    const g = findGroup(r.gid);
    const before = state.bills.length;
    state.bills = state.bills.filter((b) => b.groupId !== g.id || !isEmpty(b));
    if (state.bills.length !== before) persist();
    $app.innerHTML = groupView(g);
    document.title = `${groupTitle(g)} · ${APP_NAME}`;
    window.scrollTo(0, `group:${g.id}` === ui.lastRoute ? keepScroll : 0);
    ui.lastRoute = `group:${g.id}`;
    return;
  }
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

function facesHtml(list) {
  return `<span class="faces">${list.slice(0, 3).map((p) => avatar(p, 'sm')).join('')}${list.length > 3 ? `<span class="av sm more">+${list.length - 3}</span>` : ''}</span>`;
}

function homeView() {
  const oneOff = state.bills.filter((b) => !b.groupId);
  const groupRow = (g) => {
      const gb = groupBills(g);
      const r = groupBalances(g, gb);
      const open = r.transfers.reduce((a, t) => a + t.amount, 0);
      const status = !gb.length
        ? '<span class="chip muted">No expenses yet</span>'
        : open
          ? '<span class="chip warn">Unsettled</span>'
          : `<span class="chip ok">${I.check}Settled</span>`;
      return `<li class="bill-row">
        <button type="button" class="bill-open" data-action="open-group" data-id="${g.id}">
          ${facesHtml(g.people)}
          <span class="bill-meta"><strong>${esc(groupTitle(g))}</strong><small>${g.people.length} people · ${gb.length} expense${gb.length === 1 ? '' : 's'}</small></span>
          <span class="bill-amt"><strong>${money(r.spent, g)}</strong>${status}</span>
        </button>
      </li>`;
  };
  const groups = state.groups.filter((g) => !g.archived).map(groupRow).join('');
  const archived = state.groups.filter((g) => g.archived);
  const list = oneOff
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
          ${facesHtml(b.people)}
          <span class="bill-meta"><strong>${esc(billTitle(b))}</strong><small>${b.category ? `${cat(b.category)[1]} · ` : ''}${dateLabel(b.createdAt)} · ${b.people.length} people</small></span>
          <span class="bill-amt"><strong>${money(r.grandTotal, b)}</strong>${status}</span>
        </button>
        <button type="button" class="icon-btn ghost" data-action="delete-bill" data-id="${b.id}" aria-label="Delete ${esc(billTitle(b))}">${I.trash}</button>
      </li>`;
    })
    .join('');

  const hasAny = state.bills.length || state.groups.length;
  if (ui.search) {
    return `<header class="topbar home-top search-top">
        <label class="search-box">${I.search}<input id="search" data-field="search" type="search" value="${esc(ui.query)}" placeholder="Search names, items, notes" autocomplete="off" enterkeyhint="search"></label>
        <button type="button" class="btn text" data-action="toggle-search">Cancel</button>
      </header>
      <main class="screen"><div id="search-results">${searchResults(ui.query)}</div></main>`;
  }
  return `<header class="topbar home-top">
      <div class="brand"><span class="logo" aria-hidden="true">${I.receipt}</span>${APP_NAME}</div>
      <span class="top-actions">
        ${hasAny ? `<button type="button" class="icon-btn" data-action="toggle-search" aria-label="Search">${I.search}</button>` : ''}
        <button type="button" class="icon-btn" data-action="settings" aria-label="Settings">${I.gear}</button>
      </span>
    </header>
    <main class="screen">
      ${
        hasAny
          ? `${groups ? `<section><h2 class="section-title">Groups</h2><ul class="bill-list">${groups}</ul></section>` : ''}
             ${list ? `<section><h2 class="section-title">${groups ? 'One-off splits' : 'Your splits'}</h2><ul class="bill-list">${list}</ul></section>` : ''}
             ${archived.length ? `<details class="members archived"><summary><span class="section-title">Archived groups · ${archived.length}</span>${I.chev}</summary><ul class="bill-list">${archived.map(groupRow).join('')}</ul></details>` : ''}`
          : `<section class="hero">
              <div class="hero-art" aria-hidden="true">
                <span class="av lg" style="--c:${COLORS[0]}">A</span><span class="av lg" style="--c:${COLORS[1]}">B</span><span class="av lg" style="--c:${COLORS[2]}">C</span>
              </div>
              <h1>Split any bill in seconds</h1>
              <p>Split one bill now, or start a group for a trip or your housemates and keep a running tab. No sign-up, and everything stays on your phone.</p>
            </section>`
      }
    </main>
    <footer class="bottombar">
      <button type="button" class="btn outline" data-action="new-group">${I.people}New group</button>
      <button type="button" class="btn primary grow" data-action="new-bill">${I.plus}New split</button>
    </footer>`;
}

function balanceLabel(n, g) {
  if (n > 0) return `<span class="ok-text">gets back ${money(n, g)}</span>`;
  if (n < 0) return `<span class="warn-text">owes ${money(-n, g)}</span>`;
  return '<span class="muted">settled up</span>';
}

function groupView(g) {
  const bills = groupBills(g).sort((a, b) => b.createdAt - a.createdAt);
  const r = groupBalances(g, bills);
  const name = (id) => esc(g.people.find((p) => p.id === id)?.name || 'Someone');
  const pp = (id) => g.people.find((p) => p.id === id) || { name: '?', color: 0 };
  const few = g.people.length < 2;
  const setup = bills.length === 0;
  const inGroup = new Set(g.people.map((p) => p.name.toLowerCase()));
  const recent = state.recent.filter((n) => !inGroup.has(n.toLowerCase())).slice(0, 8);
  const members = `<div class="add-row">
      <input id="new-member" data-field="new-member" placeholder="Add a name" autocomplete="off" autocapitalize="words" enterkeyhint="done" maxlength="40">
      <button type="button" class="btn primary" data-action="add-member">Add</button>
    </div>
    ${recent.length ? `<div class="recent"><small>Recent</small><div class="chips">${recent.map((n) => `<button type="button" class="chip add" data-action="add-member-recent" data-name="${esc(n)}">${I.plus}${esc(n)}</button>`).join('')}</div></div>` : ''}
    <ul class="people">${g.people
      .map((p) => `<li>${avatar(p)}<input data-field="member-name" data-id="${p.id}" value="${esc(p.name)}" aria-label="Name" maxlength="40" autocapitalize="words">
        ${g.people.length > 1 ? `<button type="button" class="icon-btn ghost" data-action="remove-member" data-id="${p.id}" aria-label="Remove ${esc(p.name)}">${I.x}</button>` : ''}</li>`)
      .join('')}</ul>`;

  const body = setup
    ? `<h1 class="q">Who's in this group?</h1>${members}<p class="hint">${few ? 'Add everyone who shares costs: travel buddies, housemates, the barkada.' : 'You can add more people later. Next, add the first expense.'}</p>`
    : `${g.archived ? `<p class="banner info">${I.archive}<span>This group is archived. <button type="button" class="link" data-action="archive-group">Unarchive</button></span></p>` : ''}
      ${r.unconverted.length ? `<p class="banner">${I.warn}<span>${r.unconverted.length} expense${r.unconverted.length > 1 ? 's need' : ' needs'} an exchange rate before it counts. Open it and enter the rate.</span></p>` : ''}
      <section class="card total-card">
        <small>Total spent</small><div class="grand">${money(r.spent, g)}</div>
        <dl><div><dt>${bills.length} expense${bills.length === 1 ? '' : 's'} · ${g.people.length} people</dt><dd>${r.transfers.length ? `${r.transfers.length} payment${r.transfers.length === 1 ? '' : 's'} to settle` : bills.length ? 'All settled' : ''}</dd></div></dl>
      </section>
      ${
        bills.length
          ? `<section><h2 class="section-title">Settle up</h2>
          ${
            r.transfers.length
              ? `<ul class="transfers">${r.transfers
                  .map((t) => `<li>
                <span class="pair">${avatar(pp(t.from), 'sm')}<span class="arrow">${I.arrow}</span>${avatar(pp(t.to), 'sm')}</span>
                <span class="who"><span class="line"><strong>${name(t.from)}</strong> pays ${name(t.to)}</span><b>${money(t.amount, g)}</b></span>
                <button type="button" class="icon-btn ghost sm" data-action="remind" data-from="${t.from}" data-to="${t.to}" data-amount="${t.amount}" aria-label="Send ${name(t.from)} a reminder">${I.bell}</button>
                <button type="button" class="btn small outline" data-action="record-payment" data-from="${t.from}" data-to="${t.to}" data-amount="${t.amount}">Record</button>
              </li>`)
                  .join('')}</ul>${payCard(r.transfers.some((t) => isMe(pp(t.to))))}<small class="muted">Tap Record when someone pays the full amount.</small>
                <button type="button" class="btn text record-other" data-action="other-payment">${I.plus}Record a different amount</button>`
              : `<p class="banner ok">${I.check}<span>Everyone is settled up.</span></p>`
          }</section>
        <section><h2 class="section-title">Balances</h2><ul class="balances">${g.people
          .map((p) => `<li>${avatar(p, 'sm')}<span class="name">${esc(p.name)}</span>${balanceLabel(r.net[p.id] || 0, g)}</li>`)
          .join('')}</ul></section>`
          : `<section class="card empty-group"><strong>No expenses yet</strong><p class="muted">Add the first one. Each expense can be split equally or by item, and balances carry over until everyone settles up.</p></section>`
      }
      ${
        bills.length
          ? `<section><h2 class="section-title">Expenses</h2><ul class="bill-list">${bills
              .map((b) => {
                const br = computeBill(b);
                const payers = br.perPerson.filter((x) => x.paid).map((x) => esc(x.name));
                return `<li class="bill-row"><button type="button" class="bill-open" data-action="open-bill" data-id="${b.id}">
                  <span class="bill-meta"><strong>${esc(billTitle(b))}</strong><small>${b.category ? `${cat(b.category)[1]} · ` : ''}${dateLabel(b.createdAt)} · ${payers.length ? `${payers.join(', ')} paid` : 'nobody paid yet'}</small></span>
                  <span class="bill-amt"><strong>${money(br.grandTotal, b)}</strong><small class="${rateFor(g, b) ? 'muted' : 'warn-text'}">${
                    b.currency !== g.currency
                      ? rateFor(g, b)
                        ? `≈ ${money(Math.round(br.grandTotal * rateFor(g, b)), g)}`
                        : 'needs a rate'
                      : b.people.length < g.people.length
                        ? `${b.people.length} of ${g.people.length} people`
                        : 'everyone'
                  }</small></span>
                </button></li>`;
              })
              .join('')}</ul></section>`
          : ''
      }
      ${
        g.payments.length
          ? `<section><h2 class="section-title">Payments made</h2><ul class="balances">${g.payments
              .slice()
              .reverse()
              .map((x) => `<li>${avatar(pp(x.from), 'sm')}<span class="name"><strong>${name(x.from)}</strong> paid ${name(x.to)}<small>${dateLabel(x.at)}</small></span><span>${money(x.amount, g)}</span>
                <button type="button" class="icon-btn ghost" data-action="delete-payment" data-id="${x.id}" aria-label="Remove payment">${I.x}</button></li>`)
              .join('')}</ul></section>`
          : ''
      }
      ${categoryBars(g, bills)}
      <details class="members" ${ui.membersOpen ? 'open' : ''}><summary><span class="section-title">Members · ${g.people.length}</span>${I.chev}</summary>${members}</details>
      <div class="row-actions">
        <button type="button" class="btn text" data-action="archive-group">${I.archive}${g.archived ? 'Unarchive' : 'Archive'}</button>
        <button type="button" class="btn text danger" data-action="delete-group">${I.trash}Delete</button>
      </div>`;

  return `<header class="topbar">
      <button type="button" class="icon-btn" data-action="home" aria-label="Back to home">${I.back}</button>
      <input id="group-name" class="title-input" data-field="group-name" value="${esc(g.name)}" placeholder="Group name, e.g. Boracay trip" aria-label="Group name" maxlength="60" enterkeyhint="next">
    </header>
    <main class="screen">${body}</main>
    <footer class="bottombar">
      ${setup ? '' : `<button type="button" class="icon-btn" data-action="share-group" aria-label="Share balances">${I.share}</button>`}
      <button type="button" class="btn primary grow" data-action="group-bill" ${few ? 'disabled' : ''}>${I.plus}Add expense</button>
    </footer>`;
}

function payCard(show) {
  if (!show) return '';
  const p = pay();
  if (!payInfo() && !p.qr) {
    return `<p class="pay-card hint-card">${I.qr}<span>Add your GCash or Maya number in <button type="button" class="link" data-action="settings">Settings</button> so friends know where to send money.</span></p>`;
  }
  return `<div class="pay-card card">
    <span><strong>How to pay you</strong><small>${esc(payInfo() || 'Your QR code')}</small></span>
    <span class="pay-btns">
      ${p.qr ? `<button type="button" class="btn small outline" data-action="show-qr">${I.qr}QR</button>` : ''}
      ${payInfo() ? `<button type="button" class="btn small outline" data-action="copy-pay" aria-label="Copy payment details">${I.copy}Copy</button>` : ''}
    </span>
  </div>`;
}

function categoryBars(g, bills) {
  if (bills.length < 2) return '';
  const rows = byCategory(bills, (b, c) => Math.round(c * rateFor(g, b)));
  if (rows.length < 2 && rows[0]?.key === 'other') return '';
  const max = rows[0]?.amount || 1;
  return `<section><h2 class="section-title">Spending by category</h2><ul class="cat-bars card">${rows
    .map(({ key, amount }) => {
      const [, label, color] = cat(key);
      return `<li><span class="cl">${label}</span><span class="bar"><i style="width:${Math.max(2, (amount / max) * 100)}%;background:${color}"></i></span><span class="ca">${money(amount, g)}</span></li>`;
    })
    .join('')}</ul></section>`;
}

function searchResults(q) {
  const t = q.trim().toLowerCase();
  if (!t) return '<p class="hint">Search for a person, an item, a note or a category.</p>';
  const has = (...xs) => xs.some((x) => String(x || '').toLowerCase().includes(t));
  const rows = [];
  for (const g of state.groups) {
    if (has(g.name, ...g.people.map((p) => p.name))) {
      rows.push(`<li class="bill-row"><button type="button" class="bill-open" data-action="open-group" data-id="${g.id}">
        <span class="bill-meta"><strong>${esc(groupTitle(g))}</strong><small>Group · ${esc(g.people.map((p) => p.name).join(', '))}</small></span></button></li>`);
    }
  }
  for (const b of state.bills) {
    const items = b.items.filter((i) => has(i.name)).map((i) => i.name);
    if (has(b.title, billTitle(b), b.note, b.category && cat(b.category)[1], ...b.people.map((p) => p.name)) || items.length) {
      const g = groupOf(b);
      const ctx = [g ? `in ${groupTitle(g)}` : dateLabel(b.createdAt), items.length ? items.slice(0, 2).join(', ') : b.note].filter(Boolean);
      rows.push(`<li class="bill-row"><button type="button" class="bill-open" data-action="open-bill" data-id="${b.id}">
        <span class="bill-meta"><strong>${esc(billTitle(b))}</strong><small>${esc(ctx.join(' · '))}</small></span>
        <span class="bill-amt"><strong>${money(computeBill(b).grandTotal, b)}</strong></span></button></li>`);
    }
  }
  return rows.length ? `<ul class="bill-list">${rows.join('')}</ul>` : `<p class="hint">Nothing matches “${esc(q)}”.</p>`;
}

function groupShareText(g) {
  const bills = groupBills(g);
  const r = groupBalances(g, bills);
  const m = (c) => money(c, g);
  const width = Math.max(...g.people.map((p) => p.name.length));
  const nm = (id) => g.people.find((p) => p.id === id)?.name || '?';
  const lines = [`${groupTitle(g)}: ${m(r.spent)} spent over ${bills.length} expense${bills.length === 1 ? '' : 's'}`, ''];
  for (const p of g.people) {
    const n = r.net[p.id] || 0;
    lines.push(`${p.name.padEnd(width)}  ${n > 0 ? `gets back ${m(n)}` : n < 0 ? `owes ${m(-n)}` : 'settled up'}`);
  }
  if (r.transfers.length) {
    lines.push('', 'To settle up:');
    r.transfers.forEach((t) => lines.push(`• ${nm(t.from)} → ${nm(t.to)}: ${m(t.amount)}`));
    const me = g.people.find(isMe);
    if (me && payInfo() && r.transfers.some((t) => t.to === me.id)) lines.push('', `Pay ${me.name}: ${payInfo()}`);
  } else lines.push('', 'Everyone is settled up.');
  lines.push('', `Split with ${APP_NAME}`);
  return lines.join('\n');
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
      <button type="button" class="icon-btn" data-action="back" aria-label="${b.groupId ? 'Back to group' : 'Back to all splits'}">${I.back}</button>
      <input class="title-input" data-field="title" value="${esc(b.title)}" placeholder="${esc(billTitle({ ...b, title: '' }))}" aria-label="Name this split" maxlength="60" enterkeyhint="done">
    </header>
    ${stepper(b, step)}
    <main class="screen">${body}</main>
    <footer class="bottombar" data-live="footer"></footer>`;
}

function peopleView(b) {
  const inBill = new Set(b.people.map((p) => p.name.toLowerCase()));
  const g = groupOf(b);
  const left = g ? g.people.filter((p) => !inBill.has(p.name.toLowerCase())) : [];
  left.forEach((p) => inBill.add(p.name.toLowerCase()));
  const recent = state.recent.filter((n) => !inBill.has(n.toLowerCase())).slice(0, g ? 6 : 10);
  return `<h1 class="q">Who's splitting${g ? ' this one' : ''}?</h1>
    ${g ? `<p class="hint">Everyone in ${esc(groupTitle(g))} is in by default. Remove anyone who wasn't part of this expense.</p>` : ''}
    ${
      left.length
        ? `<div class="recent"><small>Add back from the group</small><div class="chips">${left
            .map((p) => `<button type="button" class="chip add" data-action="add-recent" data-name="${esc(p.name)}">${I.plus}${esc(p.name)}</button>`)
            .join('')}</div></div>`
        : ''
    }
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
  const g = groupOf(b);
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
          <span class="sym">${esc(CURRENCIES[cur]?.symbol || '')}</span>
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

  const curRow = `<div class="cur-row">
      <label class="btn outline scan-btn">${I.camera}Scan receipt<input type="file" accept="image/*" data-scan hidden></label>
      <label class="cur"><span class="sr-only">Currency</span><select data-field="currency" aria-label="Currency">${Object.keys(CURRENCIES)
        .map((c) => `<option value="${c}" ${c === cur ? 'selected' : ''}>${CURRENCIES[c].symbol} ${c}</option>`)
        .join('')}</select></label>
    </div>
    ${
      g && cur !== g.currency
        ? `<label class="rate card"><span>Exchange rate: 1 ${cur} =</span><input data-field="rate" value="${esc(b.rate || '')}" inputmode="decimal" placeholder="0.00" aria-label="Exchange rate"><span>${g.currency}</span></label>`
        : ''
    }`;
  const details = `<section class="card details">
      <span class="field-label">Category</span>
      <div class="chips cats">${CATEGORIES.map(
        ([k, l, c]) => `<button type="button" class="chip cat ${b.category === k ? 'on' : ''}" style="--cc:${c}" data-action="category" data-cat="${k}" aria-pressed="${b.category === k}"><i></i>${l}</button>`
      ).join('')}</div>
      <label class="field-label" for="note">Note</label>
      <input id="note" data-field="note" value="${esc(b.note || '')}" placeholder="Optional, e.g. Paid with Ana's card" maxlength="200" autocomplete="off">
    </section>`;
  return `${curRow}
    ${segmented(
      [
        ['total', 'One total'],
        ['items', 'By item'],
      ],
      b.mode,
      'mode',
      'mode'
    )}
    ${main}
    ${extrasView(b)}
    ${details}`;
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
    ${
      b.groupId
        ? `<p class="banner info">${I.people}<span>This expense counts toward <strong>${esc(groupTitle(groupOf(b)))}</strong>. Settle up there, across all expenses. <button type="button" class="link" data-action="back">See balances</button></span></p>`
        : `<section>
      <h2 class="section-title">Settle up</h2>
      <div data-live="transfers"></div>
    </section>
    ${state.groups.some((x) => !x.archived) ? `<button type="button" class="btn outline block" data-action="move-to-group">${I.people}Add to a group</button>` : ''}`
    }
    <section>
      <h2 class="section-title">Everyone's share</h2>
      <ul class="shares" data-live="shares"></ul>
    </section>
    <button type="button" class="btn text danger" data-action="delete-bill">${I.trash}Delete this ${b.groupId ? 'expense' : 'split'}</button>`;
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
    const gg = groupOf(b);
    const conv = gg && b.currency !== gg.currency && rateFor(gg, b) ? ` ≈ ${money(Math.round(r.grandTotal * rateFor(gg, b)), gg)}` : '';
    parts.footer = `<div class="foot-info"><small>Total${conv}</small><strong>${m(r.grandTotal)}</strong></div>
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
              ${paid ? '' : `<button type="button" class="icon-btn ghost sm" data-action="remind" data-from="${t.from}" data-to="${t.to}" data-amount="${t.amount}" aria-label="Send ${esc(from.name)} a reminder">${I.bell}</button>`}
              <button type="button" class="btn small ${paid ? 'ok' : 'outline'}" data-action="mark-paid" data-key="${k}" aria-pressed="${paid}">${paid ? I.check + 'Paid' : 'Mark paid'}</button>
            </li>`;
          })
          .join('')}</ul>
        ${payCard(r.transfers.some((t) => !b.settled[transferKey(t)] && isMe(person(b, t.to))))}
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
    parts.footer = b.groupId
      ? `<button type="button" class="icon-btn" data-action="share" aria-label="Share this expense">${I.share}</button>
      <button type="button" class="btn primary grow" data-action="done">Save to group</button>`
      : `<button type="button" class="btn outline" data-action="done">Done</button>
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
    const me = b.people.find(isMe);
    if (me && payInfo() && r.transfers.some((t) => t.to === me.id)) lines.push('', `Pay ${me.name}: ${payInfo()}`);
  }
  if (b.note) lines.push('', `Note: ${b.note}`);
  lines.push('', `Split with ${APP_NAME}`);
  return lines.join('\n');
}

// ---------- settings ----------
/** Record a partial payment, or any payment between two members. */
function openPaymentSheet(g) {
  const t = groupBalances(g, groupBills(g)).transfers[0];
  const opts = (sel) => g.people.map((p) => `<option value="${p.id}" ${p.id === sel ? 'selected' : ''}>${esc(p.name)}</option>`).join('');
  const sym = CURRENCIES[g.currency]?.symbol || '';
  $settings.innerHTML = `<form method="dialog" class="sheet">
    <h2>Record a payment</h2>
    <label class="field-label" for="p-from">Who paid</label>
    <select id="p-from">${opts(t?.from)}</select>
    <label class="field-label" for="p-to">Who received it</label>
    <select id="p-to">${opts(t?.to)}</select>
    <label class="field-label" for="p-amt">Amount</label>
    <label class="money"><span>${esc(sym)}</span><input id="p-amt" inputmode="decimal" autocomplete="off" placeholder="0.00" value="${t ? t.amount / 100 : ''}"></label>
    <p class="sheet-error warn-text" id="p-err" role="alert"></p>
    <div class="sheet-actions">
      <button type="button" class="btn text" value="cancel" id="p-cancel">Cancel</button>
      <button type="submit" class="btn primary" value="save">Record payment</button>
    </div>
  </form>`;
  const form = $settings.querySelector('form');
  $settings.querySelector('#p-cancel').onclick = () => $settings.close();
  form.onsubmit = (e) => {
    e.preventDefault();
    const from = form.querySelector('#p-from').value;
    const to = form.querySelector('#p-to').value;
    const amount = toCents(form.querySelector('#p-amt').value);
    const err = form.querySelector('#p-err');
    if (from === to) return (err.textContent = 'Choose two different people.');
    if (amount <= 0) return (err.textContent = 'Enter an amount.');
    const pay = { id: uid(), from, to, amount, at: Date.now() };
    g.payments.push(pay);
    native.tap('Medium');
    persist();
    $settings.close();
    render();
    toast('Payment recorded', () => {
      g.payments = g.payments.filter((x) => x !== pay);
      persist();
      render();
    });
  };
  $settings.onclose = null;
  $settings.onclick = (e) => {
    if (e.target === $settings) $settings.close();
  };
  $settings.showModal();
  const amt = $settings.querySelector('#p-amt');
  amt.focus();
  amt.select();
}

function openMoveSheet(b) {
  const groups = state.groups.filter((g) => !g.archived);
  $settings.innerHTML = `<div class="sheet">
    <h2>Add to a group</h2>
    <p class="muted small">People are matched by name. Anyone not in the group yet is added to it.</p>
    <ul class="bill-list">${groups
      .map((g) => `<li class="bill-row"><button type="button" class="bill-open" data-move="${g.id}">${facesHtml(g.people)}<span class="bill-meta"><strong>${esc(groupTitle(g))}</strong><small>${g.people.length} people</small></span></button></li>`)
      .join('')}</ul>
    <div class="sheet-actions"><span></span><button type="button" class="btn text" data-close>Cancel</button></div>
  </div>`;
  $settings.onclick = (e) => {
    if (e.target === $settings || e.target.closest('[data-close]')) return $settings.close();
    const btn = e.target.closest('[data-move]');
    if (!btn) return;
    const g = findGroup(btn.dataset.move);
    const bCopy = snapshot(b);
    const gCopy = JSON.parse(JSON.stringify(g));
    moveToGroup(b, g);
    $settings.close();
    go(`g/${g.id}`);
    toast(`Added to ${groupTitle(g)}`, () => {
      Object.assign(g, gCopy);
      restore(bCopy);
      go(`b/${bCopy.id}/settle`);
    });
  };
  $settings.onclose = () => ($settings.onclick = null);
  $settings.showModal();
}

function moveToGroup(b, g) {
  const map = {};
  for (const p of b.people) {
    let gp = g.people.find((x) => x.name.toLowerCase() === p.name.toLowerCase()) || (isMe(p) && g.people.find(isMe));
    if (!gp) {
      gp = { id: uid(), name: p.name, color: nextColor(g.people) };
      g.people.push(gp);
    }
    map[p.id] = gp.id;
  }
  const mid = (id) => map[id] || id;
  const remap = (obj) => Object.fromEntries(Object.entries(obj || {}).map(([k, v]) => [mid(k), v]));
  b.people = b.people.map((p) => ({ ...g.people.find((x) => x.id === map[p.id]) }));
  b.items.forEach((it) => (it.people = it.people.map(mid)));
  b.paidBy = mid(b.paidBy);
  b.paid = remap(b.paid);
  b.weights = remap(b.weights);
  b.exact = remap(b.exact);
  b.settled = {};
  b.groupId = g.id;
  persist(b);
}

function openQr() {
  const me = state.settings.myName || 'me';
  $settings.innerHTML = `<div class="sheet qr-sheet">
    <h2>Scan to pay ${esc(me)}</h2>
    <img src="${pay().qr}" alt="Payment QR code">
    ${payInfo() ? `<p>${esc(payInfo())}</p>` : ''}
    <button type="button" class="btn primary block" data-close>Done</button>
  </div>`;
  $settings.onclick = (e) => {
    if (e.target === $settings || e.target.closest('[data-close]')) $settings.close();
  };
  $settings.onclose = () => ($settings.onclick = null);
  $settings.showModal();
}

/** Shrink a QR photo so it stays small in storage. */
function readQr(file) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const scale = Math.min(1, 700 / Math.max(img.width, img.height));
      const c = document.createElement('canvas');
      c.width = Math.round(img.width * scale);
      c.height = Math.round(img.height * scale);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(img.src);
      resolve(c.toDataURL('image/jpeg', 0.88));
    };
    img.onerror = reject;
    img.src = URL.createObjectURL(file);
  });
}

async function onScan(input) {
  const file = input.files?.[0];
  input.value = '';
  const b = findBill(route().id);
  if (!file || !b) return;
  showProgress(0, 'Getting ready');
  try {
    const { scanReceipt } = await import('./scan.js');
    const res = await scanReceipt(file, showProgress);
    hideProgress();
    if (!res.items.length) return toast('No items found. Try a flat, well-lit photo');
    const copy = snapshot(b);
    b.mode = 'items';
    b.items = b.items.filter((i) => i.name || i.price);
    res.items.forEach((it) => b.items.push({ id: uid(), name: it.name, price: it.price, people: [] }));
    if (res.total) b.receiptTotal = res.total;
    if (res.servicePct && !b.extras.servicePct) b.extras.servicePct = res.servicePct;
    if (!b.category) b.category = 'food';
    ui.extrasOpen = !!(res.total || res.servicePct);
    persist(b);
    render();
    toast(`Added ${res.items.length} items. Check them against the receipt`, () => restore(copy));
  } catch (err) {
    hideProgress();
    console.error(err);
    toast('Could not read that photo. Please try again');
  }
}

function openSettings() {
  $settings.innerHTML = `<form method="dialog" class="sheet">
    <h2>Settings</h2>
    <label class="field-label" for="s-name">Your name</label>
    <input id="s-name" value="${esc(state.settings.myName)}" maxlength="40" autocapitalize="words">
    <label class="field-label" for="s-cur">Default currency</label>
    <select id="s-cur">${Object.keys(CURRENCIES).map((c) => `<option value="${c}" ${c === state.settings.currency ? 'selected' : ''}>${CURRENCIES[c].symbol} ${c}</option>`).join('')}</select>
    <h3>How friends pay you</h3>
    <p class="muted small">Added to shared summaries and reminders when money is owed to you.</p>
    <label class="field-label" for="s-gcash">GCash number</label>
    <input id="s-gcash" value="${esc(pay().gcash || '')}" inputmode="tel" autocomplete="off" placeholder="0917 123 4567" maxlength="20">
    <label class="field-label" for="s-maya">Maya number</label>
    <input id="s-maya" value="${esc(pay().maya || '')}" inputmode="tel" autocomplete="off" placeholder="0917 123 4567" maxlength="20">
    <label class="field-label" for="s-other">Other (bank, etc.)</label>
    <input id="s-other" value="${esc(pay().other || '')}" autocomplete="off" placeholder="e.g. BPI 1234 5678 90" maxlength="60">
    <span class="field-label">Payment QR code</span>
    <div class="qr-row">
      ${pay().qr ? `<img src="${pay().qr}" alt="Your QR code" id="s-qr-img">` : '<span class="muted small" id="s-qr-img">None yet</span>'}
      <label class="btn small outline">${I.qr}${pay().qr ? 'Change' : 'Add from photos'}<input type="file" accept="image/*" id="s-qr" hidden></label>
      ${pay().qr ? '<button type="button" class="btn small text" id="s-qr-rm">Remove</button>' : ''}
    </div>
    <p class="muted small about">${APP_NAME} 1.0 · Everything is saved only on this device. Nothing is uploaded, and receipt photos are read on your phone.</p>
    <div class="sheet-actions">
      <button type="button" class="btn text danger" id="s-clear">Delete everything</button>
      <button class="btn primary" value="save">Save</button>
    </div>
  </form>`;
  $settings.querySelector('#s-clear').onclick = () => {
    const copy = JSON.parse(JSON.stringify(state.bills));
    const gcopy = JSON.parse(JSON.stringify(state.groups));
    state.bills = [];
    state.groups = [];
    persist();
    $settings.close();
    render();
    toast('Deleted all splits and groups', () => {
      state.bills = copy;
      state.groups = gcopy;
      persist();
      render();
    });
  };
  let qr = pay().qr || '';
  $settings.querySelector('#s-qr').onchange = async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      qr = await readQr(f);
      const old = $settings.querySelector('#s-qr-img');
      const img = document.createElement('img');
      img.src = qr;
      img.alt = 'Your QR code';
      img.id = 's-qr-img';
      old.replaceWith(img);
    } catch {
      toast('Could not open that image');
    }
  };
  const rm = $settings.querySelector('#s-qr-rm');
  if (rm) rm.onclick = () => {
    qr = '';
    $settings.querySelector('#s-qr-img').outerHTML = '<span class="muted small" id="s-qr-img">Removed</span>';
    rm.remove();
  };
  $settings.onclick = (e) => {
    if (e.target === $settings) $settings.close();
  };
  $settings.onclose = () => {
    $settings.onclick = null;
    if ($settings.returnValue !== 'save') return;
    state.settings.pay = {
      gcash: $settings.querySelector('#s-gcash').value.trim(),
      maya: $settings.querySelector('#s-maya').value.trim(),
      other: $settings.querySelector('#s-other').value.trim(),
      qr,
    };
    state.settings.myName = $settings.querySelector('#s-name').value.trim() || 'Me';
    state.settings.currency = $settings.querySelector('#s-cur').value;
    persist();
    render();
  };
  $settings.returnValue = '';
  $settings.showModal();
}


// ---------- wiring ----------
$app.addEventListener('click', (e) => {
  const el = e.target.closest('[data-action]');
  if (!el || el.disabled) return;
  const b = route().id ? findBill(route().id) : null;
  actions[el.dataset.action]?.(el, b);
});
$app.addEventListener('input', onInput);
$app.addEventListener('change', (e) => {
  if (e.target.matches('input[data-scan]')) return onScan(e.target);
  if (e.target.tagName === 'SELECT') onInput(e);
});
$app.addEventListener('keydown', onKey);
$app.addEventListener('focusout', onBlur);
$app.addEventListener('toggle', (e) => e.target.matches?.('.members') && (ui.membersOpen = e.target.open), true);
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
