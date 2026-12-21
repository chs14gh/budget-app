'use strict';
// Budget: enter spending and income into your Google Sheet through its Apps Script web app.
// The connection URL, the last known numbers and entries waiting to sync live only in this browser.

const $ = id => document.getElementById(id);
const KEY = { url: 'budget.url', state: 'budget.state', queue: 'budget.queue' };
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} },
  del(k) { try { localStorage.removeItem(k); } catch {} },
};
const DEFAULT_CATS = ['Rent', 'Groceries', 'Eating out', 'Transport', 'Bills and phone', 'Shopping', 'Leisure', 'Other'];
const COLORS = ['#C2187A', '#F4A259', '#7B5EA7', '#3D8F7A', '#3D6FB6', '#E86A92', '#B5835A', '#8A7F85', '#5FB0C9'];
// Words that name a category, so "coffee" lands in Eating out without a tap
const WORDS = [
  ['Eating out', /coffee|caff|cappuccino|espresso|\bbar\b|lunch|dinner|pranzo|cena|pizz|restaurant|ristorante|kebab|burger|sushi|gelat|mensa|breakfast|aperitivo|snack|takeaway|deliveroo|glovo|just ?eat/i],
  ['Groceries', /grocer|supermarket|supermercato|spesa|lidl|esselunga|conad|carrefour|\bcoop\b|eurospin|\bpam\b|\bmarket|bakery|panetteria|frutta/i],
  ['Transport', /transport|\bbus\b|tram|metro|train|treno|taxi|uber|bolt|\bgtt\b|fuel|benzina|petrol|trenitalia|italo|flight|volo|parking|parcheggio|bike|scooter/i],
  ['Bills and phone', /\bbills?\b|phone|internet|electric|\bgas\b|bolletta|wifi|iliad|\btim\b|vodafone|windtre|\bluce\b|water bill|insurance/i],
  ['Shopping', /shopping|clothes|shoes|amazon|zara|h&m|ikea|decathlon|primark|uniqlo|zalando|electronics|gift|regalo/i],
  ['Leisure', /cinema|movie|netflix|spotify|\bgym\b|palestra|game|concert|museum|\bfun\b|party|disney|prime video|book|libro|ticket/i],
  ['Rent', /\brent\b|affitto|landlord/i],
];

let server = store.get(KEY.state, null);
let queue = store.get(KEY.queue, []);
let type = 'Expense', picked = '', manual = false, flushing = false, loading = false, lastError = '';
if (!Array.isArray(queue)) queue = [];

const money = v => new Intl.NumberFormat(undefined, { style: 'currency', currency: 'EUR' }).format(v || 0);
const pad = n => String(n).padStart(2, '0');
const today = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const saveQueue = () => store.set(KEY.queue, queue);

// "12,50", "12.50", "1.234,50" and "1,234.50" all read as amounts
function parseAmount(s) {
  let x = String(s || '').replace(/[^\d.,]/g, '');
  if (!x) return NaN;
  const at = Math.max(x.lastIndexOf('.'), x.lastIndexOf(','));
  if (at >= 0 && x.length - at - 1 <= 2) x = x.slice(0, at).replace(/[.,]/g, '') + '.' + x.slice(at + 1);
  else x = x.replace(/[.,]/g, '');
  return Math.round(parseFloat(x) * 100) / 100;
}

function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v; else if (k.startsWith('on')) el.addEventListener(k.slice(2), v); else el.setAttribute(k, v);
  }
  for (const kid of kids.flat()) if (kid != null && kid !== false) el.append(kid.nodeType ? kid : String(kid));
  return el;
}

let toastTimer;
function toast(text) {
  const t = $('toast');
  t.textContent = text;
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('show'), 3200);
}

// ---- talking to the sheet ----
async function call(body, url = store.get(KEY.url, '')) {
  if (!url) throw Object.assign(new Error('Not connected'), { network: false });
  const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), 30000);
  let res;
  try {
    res = body
      ? await fetch(url, { method: 'POST', body: JSON.stringify(body), headers: { 'Content-Type': 'text/plain;charset=utf-8' }, signal: ctl.signal, redirect: 'follow' })
      : await fetch(url + (url.includes('?') ? '&' : '?') + 't=' + Date.now(), { signal: ctl.signal, redirect: 'follow', cache: 'no-store' });
  } catch {
    clearTimeout(timer);
    throw Object.assign(new Error(navigator.onLine === false ? 'You are offline' : 'Could not reach your sheet'), { network: true });
  }
  let data;
  try { data = await res.json(); } catch { data = null; } finally { clearTimeout(timer); }
  if (!data) throw Object.assign(new Error('The sheet sent an unexpected reply. Check that the script allows access to Anyone.'), { network: false });
  if (!data.ok) throw Object.assign(new Error(data.error || 'The sheet refused it'), { network: false });
  return data;
}

function apply(data) {
  delete data.ok;
  server = data;
  server.at = Date.now();
  store.set(KEY.state, server);
}

async function flush() {
  if (flushing || !queue.length) return;
  flushing = true;
  render();
  try {
    while (queue.length) {
      const e = queue[0];
      try {
        apply(await call({ action: 'add', ...e }));
        queue.shift();
        lastError = '';
      } catch (err) {
        if (err.network) { lastError = err.message; break; }
        queue.shift(); // the sheet refused this one: drop it, or it blocks the rest
        toast('“' + e.name + '” was not saved: ' + err.message);
      }
      saveQueue();
      render();
    }
  } finally {
    flushing = false;
    render();
  }
}

async function refresh(quiet) {
  if (!store.get(KEY.url, '') || loading) return;
  loading = true;
  render();
  try {
    await flush();
    if (!queue.length) { apply(await call(null)); lastError = ''; }
  } catch (err) {
    lastError = err.message;
    if (!quiet) toast(err.message);
  } finally {
    loading = false;
    render();
  }
}

// ---- what the screen shows: the sheet's numbers plus entries still waiting ----
function model() {
  const s = server || { categories: DEFAULT_CATS.map(name => ({ name, amount: 0 })).concat([{ name: 'No category', amount: 0 }]), transactions: [], spent: 0, income: 0, left: 0, start: null, month: today().slice(0, 8) + '01' };
  const ym = String(s.month || today()).slice(0, 7);
  const cats = (s.categories || []).map(c => ({ ...c }));
  let { spent, income, left } = s;
  for (const e of queue) {
    left += e.type === 'Income' ? e.amount : -e.amount;
    if (e.date.slice(0, 7) !== ym) continue;
    if (e.type === 'Income') income += e.amount;
    else {
      spent += e.amount;
      const c = cats.find(c => c.name === (e.category || 'No category'));
      if (c) c.amount += e.amount;
    }
  }
  const tx = queue.map(e => ({ ...e, pending: true })).reverse().concat(s.transactions || []);
  tx.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return { ...s, ym, cats, spent, income, left, tx };
}

function names() { return (server?.categories || []).map(c => c.name).filter(n => n !== 'No category').filter(Boolean); }
function catNames() { const n = names(); return n.length ? n : DEFAULT_CATS; }

function guess(text) {
  const t = text.trim().toLowerCase();
  if (!t) return '';
  const list = catNames();
  const same = list.find(n => n.toLowerCase() === t);
  if (same) return same;
  const before = (server?.transactions || []).find(x => x.name.toLowerCase() === t && list.includes(x.category));
  if (before) return before.category;
  return WORDS.find(([n, re]) => list.includes(n) && re.test(t))?.[0] || '';
}

function dayLabel(d) {
  if (d === today()) return 'Today';
  const y = new Date(); y.setDate(y.getDate() - 1);
  if (d === y.getFullYear() + '-' + pad(y.getMonth() + 1) + '-' + pad(y.getDate())) return 'Yesterday';
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(d);
  if (!m) return d || 'No date';
  const date = new Date(+m[1], +m[2] - 1, +m[3]);
  return date.toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: m[1] == new Date().getFullYear() ? undefined : 'numeric' });
}

function render() {
  const connected = !!store.get(KEY.url, '');
  $('app').hidden = !connected;
  $('setup').hidden = connected;
  if (!connected) return;
  const v = model();
  const m = /^(\d{4})-(\d{2})/.exec(v.ym);
  $('month').textContent = m ? new Date(+m[1], +m[2] - 1, 1).toLocaleDateString(undefined, { month: 'long', year: 'numeric' }) : 'This month';

  const sync = $('sync');
  sync.classList.toggle('warn', !!lastError && !loading && !flushing);
  sync.textContent = flushing || loading ? 'Updating…'
    : queue.length ? queue.length + (queue.length === 1 ? ' entry' : ' entries') + ' waiting to sync' + (lastError ? ' · ' + lastError : '')
    : lastError ? lastError
    : server?.at ? 'Updated ' + new Date(server.at).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' })
    : '';
  $('refresh').classList.toggle('spin', loading || flushing);

  const known = v.start !== null && v.start !== undefined;
  $('leftLabel').textContent = !server ? 'Loading your sheet…' : known ? (v.left < 0 ? 'Below zero' : 'Left in account') : 'Spent this month';
  $('left').textContent = server ? money(known ? v.left : v.spent) : '–';
  $('spent').textContent = server && known ? money(v.spent) + ' spent this month' : '';
  $('income').textContent = server && v.income ? money(v.income) + ' came in' : '';
  $('setBalance').hidden = !server || known;

  // category chips
  const box = $('cats');
  box.hidden = type === 'Income';
  const want = catNames();
  if (box.dataset.names !== want.join('|')) {
    box.replaceChildren(...want.map(n => h('button', { type: 'button', 'data-cat': n, 'aria-pressed': 'false', onclick: () => { picked = picked === n ? '' : n; manual = true; paintChips(); } }, n)));
    box.dataset.names = want.join('|');
  }
  paintChips();

  // suggestions for "what for"
  const seen = [...new Set((v.tx || []).map(x => x.name).filter(Boolean))].slice(0, 30);
  const dl = $('names');
  if (dl.dataset.names !== seen.join('|')) { dl.replaceChildren(...seen.map(n => h('option', { value: n }))); dl.dataset.names = seen.join('|'); }

  // pie
  const cats = v.cats.filter(c => c.amount > 0.004).sort((a, b) => b.amount - a.amount);
  const total = cats.reduce((s, c) => s + c.amount, 0), R = 49, C = 2 * Math.PI * R;
  const pie = $('pie');
  const parts = [svg('circle', { cx: 60, cy: 60, r: R, stroke: 'var(--chip)' })];
  let at = 0;
  cats.forEach((c, i) => {
    const len = (c.amount / total) * C, gap = cats.length > 1 ? Math.min(1.2, len / 3) : 0;
    parts.push(svg('circle', { cx: 60, cy: 60, r: R, stroke: c.name === 'No category' ? '#9C8F94' : COLORS[i % COLORS.length], 'stroke-dasharray': Math.max(0, len - gap) + ' ' + (C - Math.max(0, len - gap)), 'stroke-dashoffset': -at }));
    at += len;
  });
  parts.push(svg('text', { x: 60, y: 65, 'text-anchor': 'middle' }, total ? compact(total) : '€0'));
  pie.replaceChildren(...parts);
  $('legend').replaceChildren(...(cats.length
    ? cats.map((c, i) => h('li', {}, h('span', { class: 'dot', style: 'background:' + (c.name === 'No category' ? '#9C8F94' : COLORS[i % COLORS.length]) }), h('span', { class: 'n' }, c.name), h('span', { class: 'a' }, money(c.amount)), h('span', { class: 'p' }, Math.max(1, Math.round((c.amount / total) * 100)) + '%')))
    : [h('li', { class: 'empty' }, server ? 'Nothing spent yet this month' : 'Loading…')]));

  // latest rows
  const rows = v.tx.slice(0, 40);
  $('list').replaceChildren(...(rows.length ? rows.map(x => h('li', { class: x.busy ? 'busy' : null },
    h('button', { type: 'button', onclick: () => removeEntry(x), 'aria-label': (x.pending ? 'Waiting to sync: ' : '') + x.name + ', ' + money(x.amount) + '. Tap to delete.' },
      h('span', { class: 't' }, h('div', { class: 'n' }, x.name),
        h('div', { class: 's' }, x.pending ? h('span', { class: 'wait' }, 'Waiting · ') : null, dayLabel(x.date) + ' · ' + (x.type === 'Income' ? 'Money in' : x.category || 'No category'))),
      h('span', { class: 'a' + (x.type === 'Income' ? ' plus' : '') }, (x.type === 'Income' ? '+' : '') + money(x.amount)))))
    : [h('li', { class: 'empty' }, server ? 'No entries yet. Add your first one above.' : 'Loading…')]));
}

function svg(tag, attrs, text) {
  const el = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  if (text != null) el.textContent = text;
  return el;
}
function compact(v) { return new Intl.NumberFormat(undefined, { style: 'currency', currency: 'EUR', notation: v >= 10000 ? 'compact' : 'standard', maximumFractionDigits: 0 }).format(v); }

function paintChips() {
  for (const b of $('cats').children) b.setAttribute('aria-pressed', String(b.dataset.cat === picked));
}

function setType(t) {
  type = t;
  for (const b of $('type').children) b.setAttribute('aria-pressed', String(b.dataset.type === t));
  $('name').placeholder = t === 'Income' ? 'From? Salary, scholarship…' : 'What for? Coffee, rent…';
  render();
}

// ---- actions ----
function add(e) {
  e.preventDefault();
  const amountEl = $('amount'), amount = parseAmount(amountEl.value);
  if (!(amount > 0) || amount >= 10000000) {
    amountEl.classList.remove('shake'); void amountEl.offsetWidth; amountEl.classList.add('shake');
    toast('Enter an amount');
    amountEl.focus();
    return;
  }
  const text = $('name').value.replace(/\s+/g, ' ').trim();
  const category = type === 'Income' ? '' : picked || guess(text);
  const name = text || (type === 'Income' ? 'Money in' : category || 'Expense');
  const date = /^\d{4}-\d{2}-\d{2}$/.test($('date').value) ? $('date').value : today();
  queue.push({ id: uid(), date, name, category, type, amount: Math.round(amount * 100) / 100 });
  saveQueue();
  $('add').reset();
  $('date').value = today();
  picked = ''; manual = false;
  setType('Expense');
  document.activeElement?.blur();
  toast('Added ' + money(amount) + ' · ' + name);
  flush();
}

async function removeEntry(x) {
  if (x.pending) {
    if (!confirm('Remove “' + x.name + '” (' + money(x.amount) + ')? It has not reached the sheet yet.')) return;
    queue = queue.filter(e => e.id !== x.id);
    saveQueue();
    render();
    return;
  }
  if (!confirm('Delete “' + x.name + '” (' + money(x.amount) + ', ' + dayLabel(x.date) + ') from the sheet?')) return;
  const row = server?.transactions?.find(t => t.row === x.row);
  if (row) row.busy = true;
  render();
  try {
    apply(await call({ action: 'delete', row: x.row, name: x.name, amount: x.amount }));
    toast('Deleted “' + x.name + '”');
  } catch (err) {
    if (row) row.busy = false;
    toast(err.message);
  } finally { render(); }
}

async function connect(e) {
  e.preventDefault();
  const input = $('url'), err = $('setupError'), btn = $('connectBtn');
  const url = input.value.trim();
  err.textContent = '';
  if (!/^https:\/\/script\.google(usercontent)?\.com\/.+/.test(url)) { err.textContent = 'Paste the Web app URL. It starts with https://script.google.com/macros/s/ and ends with /exec.'; return; }
  btn.disabled = true; btn.textContent = 'Connecting…';
  try {
    const data = await call(null, url);
    store.set(KEY.url, url);
    apply(data);
    lastError = '';
    input.value = '';
    render();
    toast('Connected to your sheet');
    flush();
  } catch (x) {
    err.textContent = x.network ? 'Could not reach the script. Check the URL, and that the deployment has access set to Anyone.' : x.message;
  } finally {
    btn.disabled = false; btn.textContent = 'Connect';
  }
}

async function saveBalance(e) {
  e.preventDefault();
  const raw = $('balance').value.trim(), neg = /^-/.test(raw), v = parseAmount(raw) * (neg ? -1 : 1);
  if (!isFinite(v)) { toast('Enter a number'); return; }
  const btn = $('balanceSave');
  btn.disabled = true;
  try {
    apply(await call({ action: 'balance', value: v }));
    $('balanceDlg').close();
    toast('Starting balance saved');
  } catch (err) { toast(err.message); } finally { btn.disabled = false; render(); }
}

function openBalance() {
  $('settings').open && $('settings').close();
  $('balance').value = server?.start != null ? String(server.start) : '';
  $('balanceDlg').showModal();
  setTimeout(() => $('balance').focus(), 50);
}

// ---- wiring ----
$('add').addEventListener('submit', add);
$('name').addEventListener('input', () => { if (!manual) { picked = guess($('name').value); paintChips(); } });
$('amount').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); $('name').focus(); } });
for (const b of $('type').children) b.addEventListener('click', () => setType(b.dataset.type));
$('refresh').addEventListener('click', () => refresh(false));
$('setBalance').addEventListener('click', openBalance);
$('openSettings').addEventListener('click', () => {
  const link = $('sheetLink');
  link.hidden = !server?.sheetUrl;
  if (server?.sheetUrl) link.href = server.sheetUrl;
  $('settings').showModal();
});
$('editBalance').addEventListener('click', openBalance);
$('changeUrl').addEventListener('click', () => {
  $('settings').close();
  $('url').value = store.get(KEY.url, '');
  store.del(KEY.url);
  render();
});
$('disconnect').addEventListener('click', () => {
  if (queue.length && !confirm(queue.length + ' entries have not reached the sheet yet and will be lost. Disconnect anyway?')) return;
  if (!queue.length && !confirm('Disconnect this device from your sheet?')) return;
  ['url', 'state', 'queue'].forEach(k => store.del(KEY[k]));
  server = null; queue = [];
  $('settings').close();
  render();
});
$('balanceForm').addEventListener('submit', saveBalance);
$('balanceCancel').addEventListener('click', () => $('balanceDlg').close());
for (const d of document.querySelectorAll('dialog')) d.addEventListener('click', e => { if (e.target === d) d.close(); });
$('connect').addEventListener('submit', connect);
$('copyScript').addEventListener('click', async () => {
  const text = $('scriptText').textContent;
  try { await navigator.clipboard.writeText(text); toast('Script copied'); }
  catch { $('scriptText').closest('details').open = true; toast('Select the script below and copy it'); }
});
fetch('apps-script/Code.gs').then(r => r.ok ? r.text() : Promise.reject()).then(t => { $('scriptText').textContent = t; }).catch(() => { $('scriptText').textContent = 'Could not load the script. Open apps-script/Code.gs in the GitHub repo.'; });

window.addEventListener('online', () => refresh(true));
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') refresh(true); });
setInterval(() => { if (queue.length && !flushing) flush(); }, 30000);
window.addEventListener('error', e => { console.error(e.error || e.message); });
window.addEventListener('unhandledrejection', e => { console.error(e.reason); e.preventDefault(); });

$('date').value = today();
render();
refresh(true);
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
