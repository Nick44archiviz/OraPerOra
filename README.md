# Ora per ora

App web per segnare le ore di Valentina come maestra di sci di fondo e come cameriera al ristorante — sempre aggiornata su telefono e PC, con l'export Excel pronto nello stesso schema usato dalla scuola sci.

Funziona esattamente come "Conti": gira gratis su GitHub Pages, i dati sono su Firebase (gratuito), e se vuoi la puoi far vedere anche a chi non deve modificarla (sola lettura).

## Cosa fa

- **Sci di fondo**: una giornata per volta, con tutte le categorie del foglio "Vale ore" (Scuola Sci, Agonismo, Aggregativo, Primaneve, Multisport, Biathlon, Telemark, Lingua, Richieste).
- **Ristorante**: orario di inizio e fine turno (l'app calcola le ore e l'euro in automatico), con la data di pagamento per ogni mese.
- **Riepilogo**: un colpo d'occhio sulle ore totali e sul guadagno, con un grafico per mese.
- **Esporta Excel**: a fine mese o fine stagione scarichi il file — stesse colonne, stesse formule, stessa legenda del foglio "Vale ore" originale, così è identico a quello dei colleghi maestri.
- **Importa Excel**: se un giorno il file viene aggiornato a mano dal PC (invece che dall'app), lo puoi ricaricare: l'app lo legge e aggiorna i dati.
- **Sola lettura per altri**: puoi aggiungere l'email di un'altra persona (es. la tua) perché possa guardare le ore senza modificarle.
- Installabile come icona sul telefono (iPhone e Android), con il logo "Ora per ora".

## Come metterla online (gratis)

È lo stesso identico procedimento già fatto per l'app "Conti" — se hai già un account Firebase e GitHub puoi riusarli, oppure crearne uno nuovo. Consiglio: **crea un nuovo progetto Firebase** dedicato a questa app (così le ore di lavoro restano separate dai conti), ma puoi tranquillamente usare lo **stesso account GitHub** con una repository nuova.

### 1. Crea la repository su GitHub

1. Vai su [github.com](https://github.com) (login con l'account che hai già, es. Nick44archiviz).
2. "New repository" → nome ad es. `OraApp` → Public → Create repository.
3. Carica dentro **tutti** i file e le cartelle di questo zip (trascinali nella pagina "Add file → Upload files" di GitHub, mantenendo le sottocartelle `css/`, `js/`, `icons/`).
4. Settings → Pages → Branch: `main`, cartella `/ (root)` → Save.
5. Dopo un paio di minuti il sito sarà online su `https://<tuonomeutente>.github.io/OraApp/`.

### 2. Crea il progetto Firebase

1. Vai su [console.firebase.google.com](https://console.firebase.google.com) → Aggiungi progetto → dagli un nome (es. "OraPerOra") → crealo.
2. Build → Authentication → Sign-in method → abilita **Google**.
3. Build → Firestore Database → Crea database → **modalità produzione** → scegli una zona in Europa (es. `eur3`).
4. Scheda "Regole": incolla il contenuto del file `firestore.rules` di questo zip al posto di quello che c'è, poi **Pubblica**.
5. Impostazioni progetto (l'icona dell'ingranaggio) → scorri fino a "Le tue app" → icona `</>` (Web) → dagli un nome → Registra app.
6. Ti mostrerà un blocco di codice con `apiKey`, `authDomain`, ecc.: apri `js/firebase-config.js` nel tuo progetto GitHub (matita per modificare) e sostituisci i valori `INCOLLA_QUI` con quelli mostrati da Firebase, mantenendo le virgolette. Fai commit.

### 3. Pronti

Apri il link di GitHub Pages sul telefono e sul PC: ti chiederà di accedere con Google. Una volta entrata, Valentina può iniziare a segnare le ore — restano sincronizzate ovunque acceda con lo stesso account Google.

Se qualcuno vuole vedere le ore senza modificarle, dalle Impostazioni dentro l'app si può aggiungere la sua email (deve comunque accedere con Google per vederle).

## File inclusi

```
index.html              pagina principale
css/style.css           stile (colori presi dal logo)
js/app.js               logica dell'app
js/excel.js             esporta/importa i file Excel con lo schema originale
js/backend-firebase.js  salvataggio dati su Firebase
js/backend-local.js     modalità demo (senza Firebase, solo su questo dispositivo)
js/firebase-config.js   DA COMPILARE con i tuoi dati Firebase
firestore.rules         regole di sicurezza da incollare in Firebase
manifest.webmanifest    per installare l'app come icona
sw.js                   funzionamento offline
icons/                  icone dell'app (dal logo "Ora per ora")
.nojekyll               necessario per GitHub Pages
```

## Modalità demo

Se apri il sito prima ancora di aver compilato `js/firebase-config.js`, l'app parte comunque in "modalità demo": puoi provarla, ma i dati restano solo su quel dispositivo/browser finché non colleghi Firebase.
