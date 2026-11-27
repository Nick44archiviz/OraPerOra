import { firebaseConfig } from './firebase-config.js';
import { createLocalBackend } from './backend-local.js';
import { loadExcelJS, buildSciWorkbook, buildRistoWorkbook, readSciWorkbook, readRistoWorkbook, SCI_COLS } from './excel.js';

const pad = n => String(n).padStart(2, '0');
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const r2 = n => Math.round(n * 100) / 100 + 0;
const sum = a => a.reduce((x, y) => x + y, 0);
const eur = new Intl.NumberFormat('it-IT', { style: 'currency', currency: 'EUR' });
const eur0 = new Intl.NumberFormat('it-IT', { style: 'currency', currency: 'EUR', maximumFractionDigits: 0 });
const num1 = new Intl.NumberFormat('it-IT', { maximumFractionDigits: 1 });
const fE = n => eur.format(r2(n)), fE0 = n => eur0.format(Math.round(n) + 0);
const fH = n => num1.format(r2(n || 0)) + ' h';
const dayFmt = new Intl.DateTimeFormat('it-IT', { weekday: 'short', day: 'numeric', month: 'short' });
const monFmt = new Intl.DateTimeFormat('it-IT', { month: 'long', year: 'numeric' });
const ls = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch (e) { } } };
const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const parseD = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const timeToDec = s => { const m = /^(\d{1,2}):(\d{2})$/.exec(s || ''); if (!m) return null; return r2(+m[1] + (+m[2]) / 60); };
const decToTime = n => { if (n == null || n === '') return ''; const h = Math.floor(n), mm = Math.round((n - h) * 60); return pad(h) + ':' + pad(mm === 60 ? 0 : mm); };
const todayIso = () => iso(new Date());

function defaultSeasonYear() { const d = new Date(), m = d.getMonth(); return m >= 7 ? d.getFullYear() : d.getFullYear() - 1; }
function seasonLabel(y) { return `${y}-${String((y + 1) % 100).padStart(2, '0')}`; }
function defaultCfg(job, y) {
  if (job === 'sci') return { name: '', season: seasonLabel(y), start: `${y}-11-19`, end: `${y + 1}-04-30` };
  return { name: 'Ristorante', season: seasonLabel(y), start: `${y}-11-20`, end: `${y + 1}-04-30`, rate: 15 };
}

const SCI_GROUPS = [
  { label: 'Scuola Sci (Fondo)', fields: [['b', 'Ore di lezione'], ['n', 'Di cui in tedesco'], ['o', 'Di cui su richiesta']] },
  { label: 'Agonismo', fields: [['c', 'Allenamento'], ['d', 'Prep. Sci'], ['e', 'Trasferte (giorni)'], ['f', 'Località', true]] },
  { label: 'Aggregativo', fields: [['g', 'Asilo'], ['h', 'Scuole']] },
  { label: 'Primaneve', fields: [['i', 'Asilo'], ['j', 'Scuole']] },
  { label: 'Altro', fields: [['k', 'Multisport'], ['l', 'Biathlon'], ['m', 'Telemark']] }
];
const SCI_LABELS = Object.fromEntries(SCI_GROUPS.flatMap(g => g.fields).map(f => [f[0], f[1]]));

const now = new Date();
const S = {
  user: undefined, who: null, job: ls.get('ora.job') || 'home', year: defaultSeasonYear(), month: now.getMonth(),
  sci: null, risto: null, profile: null, shared: [], ready: false, sync: 'wait', sheet: null, modal: null, q: ''
};
if (!['home', 'sci', 'risto'].includes(S.job)) S.job = 'home';
let B = null, unsubs = [], sharedUnsub = null, profUnsub = null;
const readOnly = () => !S.user || S.who !== S.user.uid;

/* ---------------------------------------------------------------- dati */
function monthsOf(cfg) {
  if (!cfg) return [];
  const out = []; let d = parseD(cfg.start), end = parseD(cfg.end);
  if (!d || !end) return out;
  let cur = null;
  while (d <= end) { if (!cur || cur.m !== d.getMonth()) { cur = { m: d.getMonth(), y: d.getFullYear(), days: [] }; out.push(cur); } cur.days.push(new Date(d)); d = addDays(d, 1); }
  return out;
}
function calcSci() {
  const cfg = S.sci && S.sci.start ? S.sci : defaultCfg('sci', S.year);
  const rows = (S.sci && S.sci.rows) || {};
  const months = monthsOf(cfg);
  const tot = Object.fromEntries(SCI_COLS.map(c => [c.k, 0]));
  let total = 0, lastDay = null;
  const perMonth = months.map(m => {
    const mt = Object.fromEntries(SCI_COLS.map(c => [c.k, 0])); let mTotal = 0;
    m.days.forEach(d => {
      const r = rows[iso(d)]; if (!r) return;
      let has = false;
      SCI_COLS.forEach(c => { const v = r[c.k]; if (c.text) return; if (typeof v === 'number' && v) { mt[c.k] += v; tot[c.k] += v; has = true; } });
      if (has) lastDay = d;
    });
    mTotal = mt.b + mt.c + mt.d + mt.g + mt.h + mt.i + mt.j + mt.k + mt.l + mt.m;
    total += mTotal;
    return { m: m.m, y: m.y, days: m.days, tot: mt, total: mTotal };
  });
  return { cfg, months: perMonth, tot, total, lastDay };
}
function calcRisto() {
  const cfg = S.risto && S.risto.start ? S.risto : defaultCfg('risto', S.year);
  const rows = (S.risto && S.risto.rows) || {};
  const payments = (S.risto && S.risto.payments) || {};
  const months = monthsOf(cfg);
  let ore = 0, euro = 0, lastDay = null;
  const perMonth = months.map(m => {
    let mOre = 0;
    m.days.forEach(d => {
      const r = rows[iso(d)]; if (!r || r.inizio == null || r.fine == null) return;
      const h = r.fine - r.inizio; if (!h) return;
      mOre += h; lastDay = d;
    });
    const mEuro = mOre * (cfg.rate || 0);
    ore += mOre; euro += mEuro;
    const mkey = `${m.y}-${pad(m.m + 1)}`;
    return { m: m.m, y: m.y, days: m.days, ore: mOre, euro: mEuro, paid: payments[mkey] || null, mkey };
  });
  return { cfg, months: perMonth, ore, euro, lastDay };
}

function startWatch() {
  unsubs.forEach(f => { try { f(); } catch (e) { } }); unsubs = [];
  S.ready = false; S.sci = null; S.risto = null; render();
  const id = S.who;
  let got = 0; const mark = () => { got++; if (got >= 2) { S.ready = true; render(); } };
  unsubs.push(B.watchData(id, 'sci', (d, cache) => { S.sci = d; S.sync = cache ? 'wait' : 'ok'; mark(); if (S.ready) render(); }, () => { S.sync = 'off'; mark(); }));
  unsubs.push(B.watchData(id, 'risto', (d, cache) => { S.risto = d; mark(); if (S.ready) render(); }, () => mark()));
}

/* ---------------------------------------------------------------- shell */
function toast(msg) { const h = document.getElementById('toastHost'); h.innerHTML = '<div class="toast" role="status">' + esc(msg) + '</div>'; clearTimeout(toast.t); toast.t = setTimeout(() => h.innerHTML = '', 3200); }
const ICON = {
  home: '<path d="M4 11.5 12 5l8 6.5V19a1 1 0 0 1-1 1h-4v-5H9v5H5a1 1 0 0 1-1-1z"/>',
  sci: '<path d="M4 20 20 4M7 9l2 2M13 15l2 2M3 7h4v4M17 13h4v4"/>',
  risto: '<path d="M6 3v8a2 2 0 0 0 4 0V3M8 11v10M17 3v7a2 2 0 0 1-2 2v0M17 12v9M17 3v7"/>',
  gear: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>'
};
const svg = k => '<svg viewBox="0 0 24 24" aria-hidden="true">' + ICON[k] + '</svg>';
const TABS = [['home', 'Riepilogo'], ['sci', 'Sci di fondo'], ['risto', 'Ristorante']];
function renderNav() {
  const on = !!S.user;
  document.getElementById('tabs').innerHTML = on ? TABS.map(([k, l]) => '<button class="tab" role="tab" data-job="' + k + '" aria-selected="' + (S.job === k) + '">' + svg(k) + '<span>' + l + '</span></button>').join('') : '';
  document.getElementById('side').innerHTML = on ? '<div class="brand"><img src="icons/icon-192.png" alt=""><span><b>Ora per ora</b><small>' + esc(S.user.name || S.user.email) + '</small></span></div>' +
    TABS.map(([k, l]) => '<button class="sidenav" role="tab" data-job="' + k + '" aria-selected="' + (S.job === k) + '">' + svg(k) + '<span>' + l + '</span></button>').join('') : '';
  document.getElementById('fab').hidden = !on || readOnly() || !S.ready || S.job === 'home';
}
function go(job) { S.job = job; ls.set('ora.job', job); renderNav(); render(); window.scrollTo({ top: 0 }); }
document.addEventListener('click', e => { const t = e.target.closest('[data-job]'); if (t) go(t.dataset.job); });
document.getElementById('fab').addEventListener('click', () => openSheet(null));

function head(title, season) {
  const st = S.sync === 'ok' ? '<span class="sync" title="Sincronizzato"><i></i><em>Sincronizzato</em></span>' : S.sync === 'off' ? '<span class="sync off" title="Non connesso"><i></i><em>Non connesso</em></span>' : '<span class="sync wait" title="Carico"><i></i><em>Carico…</em></span>';
  const who = S.shared.length ? '<select id="who" class="who" aria-label="Di chi sono le ore">' + '<option value="' + esc(S.user.uid) + '"' + (!readOnly() ? ' selected' : '') + '>Le mie ore</option>' + S.shared.map(p => '<option value="' + esc(p.uid) + '"' + (S.who === p.uid ? ' selected' : '') + '>Ore di ' + esc(p.name) + '</option>').join('') + '</select>' : '';
  return '<header class="top"><h1>' + esc(title) + '<span class="sub">Stagione ' + esc(season || seasonLabel(S.year)) + '</span></h1>' + who +
    st + (readOnly() ? '' : '<button class="iconbtn" id="gear" aria-label="Impostazioni">' + svg('gear') + '</button>') + '</header>' +
    (readOnly() && S.user ? '<div class="banner" style="margin-top:4px">Stai guardando le ore di ' + esc((S.shared.find(p => p.uid === S.who) || {}).name || 'un’altra persona') + ' in sola lettura.</div>' : '');
}

/* ---------------------------------------------------------------- grafico semplice a barre mensili */
function niceScale(lo, hi) {
  if (hi <= lo) hi = lo + 1;
  const span = hi - lo, raw = span / 4, p = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map(s => s * p).find(s => s >= raw) || raw;
  const a = 0, b = Math.ceil(hi / step) * step, t = []; for (let v = a; v <= b + step / 2; v += step) t.push(Math.round(v * 100) / 100);
  return { lo: a, hi: b, ticks: t };
}
function drawBars(el, labels, values, color, fmt) {
  const W = Math.max(260, el.clientWidth || 320), H = 190, L = 40, R = 4, T = 8, Bm = 22;
  const sc = niceScale(0, Math.max(0, ...values));
  const n = labels.length, iw = W - L - R, ih = H - T - Bm, gw = iw / n, bw = Math.min(28, gw * .5);
  const y = v => T + ih - (v - sc.lo) / (sc.hi - sc.lo || 1) * ih;
  let g = '';
  for (const t of sc.ticks) g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(t) + '" y2="' + y(t) + '" stroke="var(--line)" stroke-width="1"/><text x="' + (L - 6) + '" y="' + (y(t) + 3.5) + '" text-anchor="end">' + Math.round(t) + '</text>';
  labels.forEach((l, i) => {
    const cx = L + gw * i + gw / 2, v = values[i];
    g += '<text x="' + cx + '" y="' + (H - 6) + '" text-anchor="middle">' + l + '</text>';
    if (v) g += '<rect x="' + (cx - bw / 2) + '" y="' + y(v) + '" width="' + bw + '" height="' + (y(0) - y(v)) + '" rx="6" fill="' + color + '"/>';
    g += '<rect data-i="' + i + '" x="' + (L + gw * i) + '" y="' + T + '" width="' + gw + '" height="' + ih + '" fill="transparent"/>';
  });
  el.innerHTML = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img">' + g + '</svg><div class="readout" aria-live="polite"></div>';
  const ro = el.querySelector('.readout'), sv = el.querySelector('svg');
  const show = ev => { const r = ev.target.closest('rect[data-i]'); if (!r) return; const i = +r.dataset.i; ro.innerHTML = '<b>' + labels[i] + '</b>' + fmt(values[i]); };
  sv.addEventListener('pointermove', show); sv.addEventListener('click', show);
}

/* ---------------------------------------------------------------- viste */
function homeView() {
  const sc = calcSci(), ri = calcRisto();
  let h = head('Riepilogo', sc.cfg.season);
  h += '<section class="card hero" style="margin-top:6px"><div style="display:flex;align-items:center;gap:12px"><img class="jobmark" src="icons/icon-192.png" alt=""><div><div class="eyebrow">Stagione ' + esc(sc.cfg.season) + '</div><div class="big">' + fH(sc.total) + '<small> sci</small> · ' + fE0(ri.euro) + '<small> ristorante</small></div></div></div></section>';
  h += '<div class="grid two-col">';
  h += '<section class="card"><h2>Sci di fondo</h2><p class="hint">Ore totali per mese, stagione ' + esc(sc.cfg.season) + '.</p><div class="chart" id="ch1"></div>' +
    '<div class="kpis" style="margin-top:14px;grid-template-columns:repeat(2,1fr)"><div class="kpi"><div class="eyebrow">Ore totali</div><div class="v">' + fH(sc.total) + '</div></div><div class="kpi"><div class="eyebrow">Scuola Sci</div><div class="v">' + fH(sc.tot.b) + '</div></div></div>' +
    '<button class="btn pri" style="margin-top:14px;width:100%" data-job="sci">Apri Sci di fondo</button></section>';
  h += '<section class="card"><h2>Ristorante</h2><p class="hint">Ore e guadagno per mese, stagione ' + esc(ri.cfg.season) + '.</p><div class="chart" id="ch2"></div>' +
    '<div class="kpis" style="margin-top:14px;grid-template-columns:repeat(2,1fr)"><div class="kpi"><div class="eyebrow">Ore totali</div><div class="v">' + fH(ri.ore) + '</div></div><div class="kpi"><div class="eyebrow">Guadagno</div><div class="v pos">' + fE0(ri.euro) + '</div></div></div>' +
    '<button class="btn pri" style="margin-top:14px;width:100%" data-job="risto">Apri Ristorante</button></section>';
  h += '</div>';
  if (!sc.total && !ri.ore && !readOnly()) h += '<section class="card" style="margin-top:14px;text-align:center;padding:28px 20px"><h2>Benvenuta</h2><p class="hint" style="margin:8px auto 14px;max-width:34ch">Tocca “Nuova voce” per registrare la prima giornata, in una delle due sezioni.</p></section>';
  return h;
}
function sciView() {
  const sc = calcSci(), mm = sc.months[S.month] || sc.months[0];
  let h = head('Sci di fondo', sc.cfg.season);
  h += monthChips(sc.months);
  if (!mm) { return h + '<div class="empty-state"><b>Stagione non impostata</b>Apri le Impostazioni per definire le date.</div>'; }
  h += '<section class="card" style="margin-top:6px"><div class="eyebrow">' + capitalize(monFmt.format(new Date(mm.y, mm.m, 1))) + '</div>' +
    '<div style="margin-top:6px;font:700 32px/1.1 var(--f-display)">' + fH(mm.total) + '</div><div style="color:var(--muted);font-size:13px">ore totali nel mese</div>' +
    '<div class="ranks" style="margin-top:14px">' + SCI_GROUPS.flatMap(g => g.fields).filter(f => !f[2]).map(([k, label]) => [k, label, mm.tot[k]]).filter(x => x[2] > 0).sort((a, b) => b[2] - a[2])
      .map(([k, label, v]) => '<div class="rk"><span class="n">' + esc(label) + '</span><span class="a">' + fH(v) + '</span><span class="t"><span style="width:' + Math.min(100, v / (mm.total || 1) * 100) + '%"></span></span></div>').join('') + '</div></section>';
  h += '<section class="card" style="margin-top:14px"><h2>Giornate</h2><div class="filters"><input class="field" id="q" type="search" placeholder="Cerca per località" value="' + esc(S.q) + '" autocomplete="off"></div><div id="dayl">' + sciDayList(mm) + '</div></section>';
  return h;
}
function sciDayList(mm) {
  const q = S.q.trim().toLowerCase();
  const items = mm.days.map(d => ({ d, r: (S.sci && S.sci.rows && S.sci.rows[iso(d)]) || null })).filter(x => x.r && (!q || (x.r.f || '').toLowerCase().includes(q)));
  if (!items.length) return '<div class="empty-state"><b>Nessuna giornata registrata</b>' + (readOnly() ? '' : 'Tocca “Nuova voce” per aggiungerne una.') + '</div>';
  return items.sort((a, b) => b.d - a.d).map(({ d, r }) => {
    const total = SCI_COLS.filter(c => !c.text).reduce((s, c) => s + (Number(r[c.k]) || 0), 0);
    const parts = SCI_COLS.filter(c => !c.text && !c.skipGrandTotal && r[c.k]).map(c => SCI_LABELS[c.k] + ' ' + num1.format(r[c.k])).join(' · ');
    return '<button class="tx in" data-edit="' + iso(d) + '"><span class="mono">' + d.getDate() + '</span><span style="min-width:0"><div class="t1">' + (r.f ? esc(r.f) : (parts || 'Giornata')) + '</div><div class="t2">' + esc(dayFmt.format(d)) + (r.f && parts ? ' · ' + esc(parts) : '') + '</div></span><span class="am">' + fH(total) + '</span></button>';
  }).join('');
}
function ristoView() {
  const ri = calcRisto(), mm = ri.months[S.month] || ri.months[0];
  let h = head('Ristorante', ri.cfg.season);
  h += monthChips(ri.months);
  if (!mm) return h + '<div class="empty-state"><b>Stagione non impostata</b>Apri le Impostazioni per definire le date.</div>';
  h += '<section class="card" style="margin-top:6px"><div class="eyebrow">' + capitalize(monFmt.format(new Date(mm.y, mm.m, 1))) + '</div>' +
    '<div style="margin-top:6px;font:700 32px/1.1 var(--f-display)">' + fE(mm.euro) + '</div><div style="color:var(--muted);font-size:13px">' + fH(mm.ore) + ' a ' + fE(ri.cfg.rate || 0) + '/ora</div>' +
    '<div class="hoursout" style="margin-top:14px"><span>Pagamento ricevuto il</span>' + (readOnly() ? '<b>' + (mm.paid ? dayFmt.format(parseD(mm.paid)) : '—') + '</b>' : '<input class="field" style="max-width:170px" type="date" id="paydate" value="' + (mm.paid || '') + '" data-mkey="' + mm.mkey + '">') + '</div></section>';
  h += '<section class="card" style="margin-top:14px"><h2>Turni</h2><div id="dayl">' + ristoDayList(mm) + '</div></section>';
  return h;
}
function ristoDayList(mm) {
  const items = mm.days.map(d => ({ d, r: (S.risto && S.risto.rows && S.risto.rows[iso(d)]) || null })).filter(x => x.r && x.r.inizio != null && x.r.fine != null);
  if (!items.length) return '<div class="empty-state"><b>Nessun turno registrato</b>' + (readOnly() ? '' : 'Tocca “Nuova voce” per aggiungerne uno.') + '</div>';
  return items.sort((a, b) => b.d - a.d).map(({ d, r }) => {
    const hrs = r2(r.fine - r.inizio);
    return '<button class="tx in" data-edit="' + iso(d) + '"><span class="mono">' + d.getDate() + '</span><span style="min-width:0"><div class="t1">' + decToTime(r.inizio) + ' – ' + decToTime(r.fine) + '</div><div class="t2">' + esc(dayFmt.format(d)) + (r.note ? ' · ' + esc(r.note) : '') + '</div></span><span class="am">' + fH(hrs) + '</span></button>';
  }).join('');
}
function monthChips(months) {
  return '<div class="months" id="mchips" role="group" aria-label="Mese">' + months.map((m, i) => {
    const has = (S.job === 'sci' ? m.total : m.ore) > 0;
    return '<button class="mchip' + (has ? '' : ' empty') + '" data-m="' + i + '" aria-pressed="' + (S.month === i) + '">' + capitalize(monFmt.format(new Date(m.y, m.m, 1)).split(' ')[0].slice(0, 3)) + '</button>';
  }).join('') + '</div>';
}
function capitalize(s) { return s.charAt(0).toUpperCase() + s.slice(1); }

function loginView() {
  const demo = B && B.kind === 'local';
  return '<div class="login"><div class="logo"><img src="icons/icon-192.png" alt="Ora per ora"></div><h1>Ora per ora</h1><p>Le ore di sci di fondo e di ristorante, sempre aggiornate su telefono e PC, con l’export Excel pronto per la scuola sci.</p>' +
    (demo ? '<button class="btn pri" id="login">Entra in modalità demo</button><p class="small">Firebase non è ancora configurato: i dati restano solo su questo dispositivo.</p>' :
      '<button class="btn pri" id="login">Accedi con Google</button><p class="small">Usiamo solo il tuo indirizzo email per riconoscerti.</p>') + '<div class="err" id="lerr" role="alert"></div></div>';
}

/* ---------------------------------------------------------------- render */
function render() {
  const main = document.getElementById('main');
  renderNav();
  if (S.user === undefined) { main.innerHTML = '<div class="empty-state"><b>Carico…</b></div>'; return; }
  if (!S.user) { main.innerHTML = loginView(); return; }
  if (!S.ready) { main.innerHTML = head('Ora per ora', seasonLabel(S.year)) + '<div class="empty-state"><b>Carico le ore…</b></div>'; return; }
  main.innerHTML = S.job === 'home' ? homeView() : S.job === 'sci' ? sciView() : ristoView();
  if (S.job === 'home') { const sc = calcSci(), ri = calcRisto(); const labels = sc.months.map(m => capitalize(monFmt.format(new Date(m.y, m.m, 1)).slice(0, 3)));
    const e1 = document.getElementById('ch1'); if (e1) drawBars(e1, labels, sc.months.map(m => m.total), 'var(--green)', v => '<b>' + fH(v) + '</b>');
    const e2 = document.getElementById('ch2'); if (e2) drawBars(e2, ri.months.map(m => capitalize(monFmt.format(new Date(m.y, m.m, 1)).slice(0, 3))), ri.months.map(m => m.euro), 'var(--accent)', v => '<b>' + fE(v) + '</b>'); }
}

/* ---------------------------------------------------------------- eventi di navigazione */
document.getElementById('main').addEventListener('click', async e => {
  const id = e.target.id || (e.target.closest('button') || {}).id;
  if (id === 'login') { const er = document.getElementById('lerr'); try { await B.signIn(); } catch (x) { er.textContent = 'Accesso non riuscito: ' + (x.code || x.message); } return; }
  if (id === 'gear') return openSettings();
  const mc = e.target.closest('[data-m]'); if (mc) { S.month = +mc.dataset.m; S.q = ''; return render(); }
  const ed = e.target.closest('[data-edit]'); if (ed) return openSheet(ed.dataset.edit);
});
document.getElementById('main').addEventListener('input', e => { if (e.target.id === 'q') { S.q = e.target.value; const el = document.getElementById('dayl'); if (el) { const sc = calcSci(); el.innerHTML = sciDayList(sc.months[S.month]); } } });
document.getElementById('main').addEventListener('change', async e => {
  if (e.target.id === 'who') { S.who = e.target.value; S.month = 0; startWatch(); }
  if (e.target.id === 'paydate') {
    const mkey = e.target.dataset.mkey, v = e.target.value || null;
    try { await B.setPayment(S.who, 'risto', mkey, v); toast(v ? 'Pagamento registrato' : 'Pagamento rimosso'); } catch (er) { toast('Non riesco a salvare.'); }
  }
});

/* ---------------------------------------------------------------- scheda voce */
function openSheet(dateKey) {
  const job = S.job === 'risto' ? 'risto' : 'sci';
  const cfg = job === 'sci' ? calcSci().cfg : calcRisto().cfg;
  const edit = !!dateKey;
  const d = edit ? dateKey : iso(new Date(Math.max(+parseD(cfg.start), Math.min(+parseD(cfg.end), +new Date()))));
  const data = job === 'sci' ? ((S.sci && S.sci.rows && S.sci.rows[d]) || {}) : ((S.risto && S.risto.rows && S.risto.rows[d]) || {});
  S.sheet = { job, edit, date: d, data: Object.assign({}, data) };
  drawSheet();
}
function drawSheet() {
  const F = S.sheet, h = document.getElementById('sheetHost');
  if (!F) { h.innerHTML = ''; return; }
  const title = (F.job === 'sci' ? 'Sci di fondo' : 'Ristorante') + (F.edit ? ' · modifica' : ' · nuova giornata');
  let body;
  if (F.job === 'sci') {
    body = SCI_GROUPS.map(g => '<div class="catgroup"><span class="eyebrow">' + esc(g.label) + '</span><div class="' + (g.fields.length === 3 ? 'three' : 'two') + '">' +
      g.fields.map(([k, label, text]) => '<label>' + esc(label) + (text ? '<input class="field" id="f_' + k + '" value="' + esc(F.data[k] || '') + '" placeholder="es. Livigno" autocomplete="off">' :
        '<div class="hoursbox"><input class="field num" id="f_' + k + '" inputmode="decimal" value="' + (F.data[k] != null ? String(F.data[k]).replace('.', ',') : '') + '" placeholder="0"><span>' + (k === 'e' ? 'gg' : 'h') + '</span></div>') + '</label>').join('') + '</div></div>').join('');
  } else {
    const h0 = decToTime(F.data.inizio), h1 = decToTime(F.data.fine);
    body = '<div class="timewrap"><label>Inizio<input class="field" type="time" id="f_inizio" value="' + esc(h0) + '"></label><label>Fine<input class="field" type="time" id="f_fine" value="' + esc(h1) + '"></label></div>' +
      '<div class="hoursout"><span>Ore lavorate</span><b id="oreCalc">' + fH((F.data.fine || 0) - (F.data.inizio || 0)) + '</b></div>' +
      '<label>Note<input class="field" id="f_note" value="' + esc(F.data.note || '') + '" placeholder="facoltativo" autocomplete="off"></label>';
  }
  h.innerHTML = '<div class="scrim" id="scrim"><div class="sheet" role="dialog" aria-modal="true" aria-label="' + esc(title) + '">' +
    '<h2>' + esc(title) + '</h2><p class="hint">' + esc(dayFmt.format(parseD(F.date))) + '</p>' +
    '<div class="form"><label>Data<input class="field" type="date" id="f_date" value="' + esc(F.date) + '"></label>' + body +
    '<div class="err" id="err" role="alert"></div><div class="actions">' + (F.edit ? '<button class="btn del" id="del" type="button">Elimina</button>' : '') +
    '<button class="btn" id="cancel" type="button">Annulla</button><button class="btn pri" id="save" type="button">Salva</button></div></div></div></div>';
}
document.getElementById('sheetHost').addEventListener('input', e => {
  if (!S.sheet || S.sheet.job !== 'risto') return;
  if (e.target.id === 'f_inizio' || e.target.id === 'f_fine') {
    const i = timeToDec(document.getElementById('f_inizio').value), f = timeToDec(document.getElementById('f_fine').value);
    document.getElementById('oreCalc').textContent = fH(i != null && f != null ? f - i : 0);
  }
});
document.getElementById('sheetHost').addEventListener('click', async e => {
  const F = S.sheet; if (!F) return;
  if (e.target.id === 'scrim' || e.target.id === 'cancel') { S.sheet = null; drawSheet(); return; }
  const kind = F.job === 'sci' ? 'sci' : 'risto';
  if (e.target.id === 'del') {
    if (!F.confirmDel) { F.confirmDel = true; e.target.textContent = 'Conferma'; return; }
    try { await B.delRow(S.who, kind, F.date); S.sheet = null; drawSheet(); toast('Giornata eliminata'); } catch (er) { document.getElementById('err').textContent = 'Non riesco a eliminare.'; }
    return;
  }
  if (e.target.id === 'save') {
    const g = id => document.getElementById(id), err = document.getElementById('err');
    const dv = g('f_date').value, dd = parseD(dv);
    if (!dd) { err.textContent = 'Scegli una data valida.'; return; }
    let row = {};
    if (F.job === 'sci') {
      SCI_COLS.forEach(c => {
        const el = g('f_' + c.k); if (!el) return;
        if (c.text) { if (el.value.trim()) row[c.k] = el.value.trim(); }
        else { const n = parseFloat((el.value || '').replace(',', '.')); if (isFinite(n) && n !== 0) row[c.k] = r2(n); }
      });
      if (!Object.keys(row).length) { err.textContent = 'Inserisci almeno un valore.'; return; }
    } else {
      const i = timeToDec(g('f_inizio').value), f = timeToDec(g('f_fine').value);
      if (i == null || f == null) { err.textContent = 'Inserisci l’orario di inizio e fine.'; return; }
      if (f <= i) { err.textContent = 'L’orario di fine deve essere dopo l’inizio.'; return; }
      row = { inizio: i, fine: f }; if (g('f_note').value.trim()) row.note = g('f_note').value.trim();
    }
    const btn = e.target; btn.disabled = true; btn.textContent = 'Salvo…';
    try {
      if (F.edit && F.date !== dv) await B.delRow(S.who, kind, F.date);
      await B.putRow(S.who, kind, dv, row);
      S.sheet = null; drawSheet();
      S.month = dd.getMonth(); render();
      toast(F.edit ? 'Giornata aggiornata' : 'Giornata aggiunta');
    } catch (er) { btn.disabled = false; btn.textContent = 'Salva'; err.textContent = 'Non riesco a salvare. Controlla la connessione.'; }
  }
});
document.addEventListener('keydown', e => { if (e.key === 'Escape') { if (S.sheet) { S.sheet = null; drawSheet(); } else if (S.modal) closeModal(); } });

/* ---------------------------------------------------------------- impostazioni */
function closeModal() { S.modal = null; document.getElementById('modalHost').innerHTML = ''; }
function openSettings() {
  const sc = calcSci().cfg, ri = calcRisto().cfg;
  const v = (S.profile && S.profile.viewers) || [];
  S.modal = { kind: 'settings' };
  document.getElementById('modalHost').innerHTML = '<div class="scrim" id="mscrim"><div class="sheet" role="dialog" aria-modal="true" aria-label="Impostazioni"><h2>Impostazioni</h2><div class="form">' +
    '<div class="eyebrow">Stagione ' + esc(sc.season) + ' · Sci di fondo</div>' +
    '<label>Nome sul foglio (es. Vale)<input class="field" id="sciName" value="' + esc(sc.name) + '"></label>' +
    '<div class="two"><label>Inizio stagione<input class="field" type="date" id="sciStart" value="' + esc(sc.start) + '"></label><label>Fine stagione<input class="field" type="date" id="sciEnd" value="' + esc(sc.end) + '"></label></div>' +
    '<div class="eyebrow" style="margin-top:8px">Stagione ' + esc(ri.season) + ' · Ristorante</div>' +
    '<label>Nome sul foglio<input class="field" id="riName" value="' + esc(ri.name) + '"></label>' +
    '<div class="two"><label>Inizio stagione<input class="field" type="date" id="riStart" value="' + esc(ri.start) + '"></label><label>Fine stagione<input class="field" type="date" id="riEnd" value="' + esc(ri.end) + '"></label></div>' +
    '<label>Paga oraria (€)<input class="field num" id="riRate" inputmode="decimal" value="' + String(ri.rate || 0).replace('.', ',') + '"></label>' +
    '<div class="actions"><button class="btn pri" id="ssave" type="button">Salva impostazioni</button></div>' +
    '<div class="eyebrow" style="margin-top:14px">Excel</div>' +
    '<p class="hint" style="margin:0">Scarica il file nello stesso schema usato dalla scuola sci e dal ristorante, oppure ricaricalo se l’hai modificato da PC.</p>' +
    '<div class="actions"><button class="btn" data-x="dl-sci" type="button">Scarica Sci (Excel)</button><button class="btn" data-x="dl-risto" type="button">Scarica Ristorante (Excel)</button></div>' +
    '<div class="actions"><button class="btn" data-x="up-sci" type="button">Importa Sci da Excel</button><button class="btn" data-x="up-risto" type="button">Importa Ristorante da Excel</button></div>' +
    '<div class="eyebrow" style="margin-top:14px">Sola lettura per altri</div>' +
    '<p class="hint" style="margin:0">Chi inserisci qui, con l’email del suo account Google, potrà guardare le tue ore senza modificarle.</p>' +
    '<div id="vlist">' + viewersHtml(v) + '</div>' +
    '<div class="two"><input class="field" id="vmail" type="email" placeholder="email@gmail.com" autocomplete="off"><button class="btn" id="vadd" type="button">Aggiungi</button></div>' +
    '<div class="err" id="serr" role="alert"></div>' +
    '<div class="eyebrow" style="margin-top:14px">Account</div><p class="hint" style="margin:0">' + esc(S.user.email) + (B.kind === 'local' ? ' · modalità demo' : '') + '</p>' +
    '<div class="actions"><button class="btn" id="sclose" type="button">Chiudi</button><button class="btn del" id="slogout" type="button" style="flex:1">Esci</button></div>' +
    '</div></div></div>';
}
const viewersHtml = v => v.length ? '<div class="vchips">' + v.map(m => '<span class="vchip">' + esc(m) + '<button data-vdel="' + esc(m) + '" aria-label="Rimuovi ' + esc(m) + '">×</button></span>').join('') + '</div>' : '<p class="hint" style="margin:0">Nessuno per ora.</p>';
document.getElementById('modalHost').addEventListener('click', async e => {
  if (!S.modal) return;
  const id = e.target.id, g = k => document.getElementById(k);
  if (id === 'mscrim' || id === 'sclose' || id === 'icancel') return closeModal();
  if (S.modal.kind === 'settings') {
    if (id === 'ssave') {
      try {
        await B.setMeta(S.who, 'sci', { name: g('sciName').value.trim(), season: sc.season, start: g('sciStart').value, end: g('sciEnd').value });
        await B.setMeta(S.who, 'risto', { name: g('riName').value.trim() || 'Ristorante', season: ri.season, start: g('riStart').value, end: g('riEnd').value, rate: r2(parseFloat((g('riRate').value || '0').replace(',', '.')) || 0) });
        toast('Impostazioni salvate'); closeModal();
      } catch (er) { g('serr').textContent = 'Non riesco a salvare le impostazioni.'; }
      return;
    }
    if (id === 'slogout') { closeModal(); try { await B.signOut(); } catch (er) { } if (B.kind === 'local') toast('In modalità demo non c’è un account da chiudere.'); return; }
    if (id === 'vadd') {
      const m = g('vmail').value.trim().toLowerCase();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m)) { g('serr').textContent = 'Scrivi un indirizzo email valido.'; return; }
      const list = [...new Set([...(S.profile && S.profile.viewers || []), m])];
      try { await B.setViewers(S.user.uid, list); g('vmail').value = ''; g('serr').textContent = ''; } catch (er) { g('serr').textContent = 'Non riesco ad aggiungerlo.'; }
      return;
    }
    const del = e.target.closest('[data-vdel]');
    if (del) { const list = (S.profile.viewers || []).filter(x => x !== del.dataset.vdel); try { await B.setViewers(S.user.uid, list); } catch (er) { g('serr').textContent = 'Non riesco a rimuoverlo.'; } return; }
    const x = e.target.closest('[data-x]');
    if (x) {
      const act = x.dataset.x;
      if (act === 'dl-sci') return doExportSci();
      if (act === 'dl-risto') return doExportRisto();
      if (act === 'up-sci') return pickFile('sci');
      if (act === 'up-risto') return pickFile('risto');
    }
  }
  if (S.modal.kind === 'import' && id === 'iapply') applyImport();
});

/* ---------------------------------------------------------------- Excel */
function download(name, buf) {
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const file = new File([blob], name, { type: blob.type });
  if (/iPhone|iPad/.test(navigator.userAgent) && navigator.canShare && navigator.canShare({ files: [file] })) { navigator.share({ files: [file], title: name }).catch(() => { }); return; }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
}
async function doExportSci() {
  toast('Preparo il file Excel…');
  try { const E = await loadExcelJS(); const sc = calcSci(); const buf = await buildSciWorkbook(E, sc.cfg, (S.sci && S.sci.rows) || {}); download(`Vale ore ${sc.cfg.season}.xlsx`, buf); toast('File pronto'); }
  catch (e) { toast(e.message || 'Esportazione non riuscita.'); }
}
async function doExportRisto() {
  toast('Preparo il file Excel…');
  try { const E = await loadExcelJS(); const ri = calcRisto(); const buf = await buildRistoWorkbook(E, ri.cfg, (S.risto && S.risto.rows) || {}, (S.risto && S.risto.payments) || {}); download(`${ri.cfg.name || 'Ristorante'} ${ri.cfg.season}.xlsx`, buf); toast('File pronto'); }
  catch (e) { toast(e.message || 'Esportazione non riuscita.'); }
}
function pickFile(job) {
  const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.xlsx'; inp.style.display = 'none'; document.body.appendChild(inp);
  inp.addEventListener('change', async () => { const f = inp.files[0]; inp.remove(); if (f) await handleFile(job, f); });
  inp.click();
}
async function handleFile(job, file) {
  toast('Leggo il file…');
  try {
    const E = await loadExcelJS(); const buf = await file.arrayBuffer();
    const res = job === 'sci' ? await readSciWorkbook(E, buf) : await readRistoWorkbook(E, buf);
    if (!res.count) { toast('Non trovo giornate riconoscibili in questo file.'); return; }
    S.modal = { kind: 'import', job, res, fileName: file.name };
    drawImport();
  } catch (e) { toast('Non riesco a leggere il file: ' + (e.message || 'formato non riconosciuto')); }
}
function drawImport() {
  const M = S.modal;
  document.getElementById('modalHost').innerHTML = '<div class="scrim" id="mscrim"><div class="sheet" role="dialog" aria-modal="true" aria-label="Importa da Excel"><h2>Importa da Excel</h2><div class="form">' +
    '<p class="hint" style="margin:0">' + esc(M.fileName) + '. Trovate ' + M.res.count + ' giornate. Le date già presenti nell’app verranno sovrascritte con i valori del file.</p>' +
    (M.job === 'risto' && M.res.rate ? '<label class="irow"><input type="checkbox" id="irate" checked><span><b>Usa la paga oraria del file</b><small>' + fE(M.res.rate) + '/ora</small></span></label>' : '') +
    '<div class="err" id="ierr" role="alert"></div><div class="actions"><button class="btn" id="icancel" type="button">Annulla</button><button class="btn pri" id="iapply" type="button">Importa</button></div></div></div></div>';
}
async function applyImport() {
  const M = S.modal, g = k => document.getElementById(k), btn = g('iapply');
  btn.disabled = true; btn.textContent = 'Importo…';
  const kind = M.job;
  try {
    await B.replaceRows(S.who, kind, M.res.rows);
    if (M.job === 'risto') {
      if (M.res.payments && Object.keys(M.res.payments).length) for (const k in M.res.payments) await B.setPayment(S.who, kind, k, M.res.payments[k]);
      if (M.res.rate && g('irate') && g('irate').checked) await B.setMeta(S.who, kind, { rate: M.res.rate });
    }
    closeModal(); render(); toast('Importate ' + M.res.count + ' giornate');
  } catch (e) { btn.disabled = false; btn.textContent = 'Importa'; g('ierr').textContent = 'Importazione non riuscita: ' + (e.message || e.code || 'errore'); }
}

/* ---------------------------------------------------------------- avvio */
(async function boot() {
  renderNav(); render();
  const demo = new URLSearchParams(location.search).has('demo');
  const configured = firebaseConfig.apiKey && !/INCOLLA/.test(firebaseConfig.apiKey);
  try {
    if (configured && !demo) { const { createFirebaseBackend } = await import('./backend-firebase.js'); B = await createFirebaseBackend(); }
    else B = createLocalBackend();
  } catch (e) { B = createLocalBackend(); }
  B.onAuth(async u => {
    if (profUnsub) { try { profUnsub(); } catch (e) { } profUnsub = null; }
    if (sharedUnsub) { try { sharedUnsub(); } catch (e) { } sharedUnsub = null; }
    unsubs.forEach(f => { try { f(); } catch (e) { } }); unsubs = [];
    if (!u) { S.user = null; S.ready = false; render(); return; }
    if (u.verified === false) { S.user = null; render(); document.getElementById('lerr') && (document.getElementById('lerr').textContent = 'L’indirizzo email del tuo account non è verificato.'); return; }
    S.user = u; S.who = u.uid;
    try { await B.ensureProfile(u); } catch (e) { }
    profUnsub = B.watchProfile(u.uid, p => { S.profile = p; const m = document.getElementById('vlist'); if (m && p) m.innerHTML = viewersHtml(p.viewers || []); });
    sharedUnsub = B.watchShared(u.email, list => { S.shared = list; if (S.who !== u.uid && !list.some(p => p.uid === S.who)) { S.who = u.uid; startWatch(); } else if (S.ready) render(); });
    startWatch();
  });
})();
