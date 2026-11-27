// Backend di prova: salva tutto nel browser (localStorage). Serve per la modalità demo e per i test.
// Con ?as=nome@esempio.it si simulano utenti diversi sullo stesso browser.
const KEY = 'oraperora.local.v1';
const load = () => { try { return JSON.parse(localStorage.getItem(KEY)) || { users: {} }; } catch (e) { return { users: {} }; } };
const save = db => localStorage.setItem(KEY, JSON.stringify(db));

export function createLocalBackend() {
  const email = (new URLSearchParams(location.search).get('as') || 'demo@locale.test').toLowerCase();
  const uid = 'u_' + email.replace(/[^a-z0-9]/g, '_');
  const listeners = new Set();
  const bump = () => listeners.forEach(f => f());
  window.addEventListener('storage', bump);
  const user = id => { const db = load(); return [db, db.users[id] || (db.users[id] = { profile: null, data: {} })]; };
  const watch = reader => {
    const run = () => reader(load());
    listeners.add(run); setTimeout(run, 30);
    return () => listeners.delete(run);
  };
  const clone = x => x == null ? x : JSON.parse(JSON.stringify(x));
  return {
    kind: 'local',
    onAuth(cb) { setTimeout(() => cb({ uid, email, name: email.split('@')[0] }), 20); return () => {}; },
    async signIn() {}, async signOut() {},
    async ensureProfile(u) {
      const [db, d] = user(u.uid);
      if (!d.profile) { d.profile = { email: u.email, name: u.name, viewers: [] }; save(db); bump(); }
    },
    watchProfile(id, cb) { return watch(db => cb(clone((db.users[id] || {}).profile))); },
    watchData(id, kind, cb) { return watch(db => cb(clone(((db.users[id] || {}).data || {})[kind]), false)); },
    watchShared(mail, cb) {
      return watch(db => cb(Object.entries(db.users)
        .filter(([id, d]) => id !== uid && d.profile && (d.profile.viewers || []).includes(mail))
        .map(([id, d]) => ({ uid: id, email: d.profile.email, name: d.profile.name }))));
    },
    async putRow(id, kind, rid, row) { const [db, d] = user(id); const k = (d.data[kind] = d.data[kind] || { rows: {} }); (k.rows = k.rows || {})[rid] = row; save(db); bump(); },
    async delRow(id, kind, rid) { const [db, d] = user(id); if (d.data[kind] && d.data[kind].rows) delete d.data[kind].rows[rid]; save(db); bump(); },
    async setMeta(id, kind, meta) { const [db, d] = user(id); d.data[kind] = Object.assign({}, d.data[kind] || {}, meta); save(db); bump(); },
    async setPayment(id, kind, mkey, value) {
      const [db, d] = user(id); const k = (d.data[kind] = d.data[kind] || {});
      k.payments = Object.assign({}, k.payments || {});
      if (value == null) delete k.payments[mkey]; else k.payments[mkey] = value;
      save(db); bump();
    },
    async replaceRows(id, kind, map) { const [db, d] = user(id); const k = (d.data[kind] = d.data[kind] || { rows: {} }); k.rows = Object.assign({}, k.rows || {}, clone(map)); save(db); bump(); },
    async setViewers(id, list) { const [db, d] = user(id); d.profile = Object.assign({}, d.profile, { viewers: list }); save(db); bump(); }
  };
}
