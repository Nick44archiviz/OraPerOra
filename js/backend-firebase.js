// Backend Firebase: login Google + Firestore. Struttura dati:
//   users/{uid}                  -> { email, name, viewers: [email di chi può guardare in sola lettura] }
//   users/{uid}/data/sci         -> { season, start, end, rows: { "YYYY-MM-DD": {b,c,d,e,f,g,h,i,j,k,l,m,n,o} } }
//   users/{uid}/data/risto       -> { season, start, end, rate, rows: { "YYYY-MM-DD": {inizio,fine,note} }, payments: { "YYYY-MM": "YYYY-MM-DD" } }
import { firebaseConfig } from './firebase-config.js';
const V = '10.12.2';
const base = `https://www.gstatic.com/firebasejs/${V}/`;

export async function createFirebaseBackend() {
  const [appM, authM, fs] = await Promise.all([
    import(base + 'firebase-app.js'), import(base + 'firebase-auth.js'), import(base + 'firebase-firestore.js')
  ]);
  const app = appM.initializeApp(firebaseConfig);
  const auth = authM.getAuth(app);
  let db;
  try {
    db = fs.initializeFirestore(app, { localCache: fs.persistentLocalCache({ tabManager: fs.persistentMultipleTabManager() }) });
  } catch (e) { db = fs.getFirestore(app); }
  const uref = id => fs.doc(db, 'users', id);
  const dref = (id, kind) => fs.doc(db, 'users', id, 'data', kind);
  const noop = () => {};
  return {
    kind: 'firebase',
    onAuth(cb) {
      return authM.onAuthStateChanged(auth, u => cb(u ? { uid: u.uid, email: (u.email || '').toLowerCase(), name: u.displayName || u.email, verified: u.emailVerified } : null));
    },
    async signIn() {
      const p = new authM.GoogleAuthProvider();
      try { await authM.signInWithPopup(auth, p); }
      catch (e) {
        if (['auth/popup-blocked', 'auth/operation-not-supported-in-this-environment', 'auth/web-storage-unsupported'].includes(e.code)) return authM.signInWithRedirect(auth, p);
        if (e.code === 'auth/popup-closed-by-user' || e.code === 'auth/cancelled-popup-request') return;
        throw e;
      }
    },
    signOut() { return authM.signOut(auth); },
    async ensureProfile(u) {
      const s = await fs.getDoc(uref(u.uid));
      if (!s.exists()) await fs.setDoc(uref(u.uid), { email: u.email, name: u.name || u.email, viewers: [] });
      else if (s.data().email !== u.email) await fs.updateDoc(uref(u.uid), { email: u.email });
    },
    watchProfile(id, cb) { return fs.onSnapshot(uref(id), s => cb(s.exists() ? s.data() : null), noop); },
    watchData(id, kind, cb, err) {
      return fs.onSnapshot(dref(id, kind), s => cb(s.exists() ? s.data() : null, s.metadata.fromCache), err || noop);
    },
    watchShared(mail, cb) {
      const q = fs.query(fs.collection(db, 'users'), fs.where('viewers', 'array-contains', mail));
      return fs.onSnapshot(q, s => cb(s.docs.map(d => ({ uid: d.id, email: d.data().email, name: d.data().name || d.data().email }))), noop);
    },
    putRow(id, kind, rid, row) { return fs.setDoc(dref(id, kind), { rows: { [rid]: row } }, { merge: true }); },
    async delRow(id, kind, rid) { try { await fs.updateDoc(dref(id, kind), { ['rows.' + rid]: fs.deleteField() }); } catch (e) { /* documento inesistente: niente da togliere */ } },
    setMeta(id, kind, meta) { return fs.setDoc(dref(id, kind), meta, { merge: true }); },
    setPayment(id, kind, mkey, value) {
      return value == null
        ? fs.updateDoc(dref(id, kind), { ['payments.' + mkey]: fs.deleteField() }).catch(() => {})
        : fs.setDoc(dref(id, kind), { payments: { [mkey]: value } }, { merge: true });
    },
    replaceRows(id, kind, map) { return fs.setDoc(dref(id, kind), { rows: map }, { merge: true }); },
    setViewers(id, list) { return fs.updateDoc(uref(id), { viewers: list }); }
  };
}
