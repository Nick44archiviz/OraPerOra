// Esporta e importa i file Excel, con lo stesso schema dei file "Vale ore" e "Paradiso inverno"
// usati dalla scuola sci e dal ristorante: stessi fogli, stesse colonne, stesse formule.
// Così il file che esce dall'app è leggibile e verificabile come quello dei colleghi.

export const MESI = ['Gennaio', 'Febbraio', 'Marzo', 'Aprile', 'Maggio', 'Giugno', 'Luglio', 'Agosto', 'Settembre', 'Ottobre', 'Novembre', 'Dicembre'];
const pad = n => String(n).padStart(2, '0');
const r2 = n => Math.round(n * 100) / 100 + 0;
// Le date vengono sempre create e lette in UTC "a mezzogiorno locale fittizio" (mezzanotte UTC),
// così il fuso orario di chi apre l'app (o del server che genera il file) non sposta mai il giorno.
const iso = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
const addDays = (d, n) => { const x = new Date(d); x.setUTCDate(x.getUTCDate() + n); return x; };
// elenco di date (oggetti Date, mezzanotte UTC) da start a end incluse
function dateRange(start, end) {
  const out = []; let d = new Date(start);
  while (d <= end) { out.push(new Date(d)); d = addDays(d, 1); }
  return out;
}
const colL = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const F = (formula, result) => ({ formula, result });
const NUM = '#,##0.00;[Red]-#,##0.00';
const EUR = '#,##0.00\\ [$€-410]';

let loading = null;
export function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  if (loading) return loading;
  loading = new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
    s.onload = () => res(window.ExcelJS);
    s.onerror = () => { loading = null; rej(new Error('Non riesco a caricare il modulo Excel. Controlla la connessione e riprova.')); };
    document.head.appendChild(s);
  });
  return loading;
}

/* ============================================================ SCI DI FONDO */
// colonne B..O, nello stesso ordine del foglio "Vale ore"
export const SCI_COLS = [
  { k: 'b', head2: 'Scuola Sci (lezioni fondo)', head3: '', fill: 'FFF2CC' },
  { k: 'c', head2: 'Agonismo', head3: 'Allenamento' },
  { k: 'd', head2: 'Agonismo', head3: 'Prep.Sci' },
  { k: 'e', head2: 'Agonismo', head3: 'Trasferte (gg)' },
  { k: 'f', head2: 'Agonismo', head3: 'Località', text: true },
  { k: 'g', head2: 'Aggregativo', head3: 'Asilo' },
  { k: 'h', head2: 'Aggregativo', head3: 'Scuole' },
  { k: 'i', head2: 'Primaneve', head3: 'Asilo' },
  { k: 'j', head2: 'Primaneve', head3: 'Scuole' },
  { k: 'k', head2: 'Multisport', head3: '' },
  { k: 'l', head2: 'Biathlon', head3: '' },
  { k: 'm', head2: 'Telemark', head3: '' },
  { k: 'n', head2: '3^ Lingua', head3: '', noTotal4: false },
  { k: 'o', head2: 'Richieste', head3: '', skipGrandTotal: true }
];
const SCI_GRAND = SCI_COLS.filter(c => !c.text && !c.skipGrandTotal).map(c => c.k);
const SCI_MESI = ['NOVEMBRE', 'DICEMBRE', 'GENNAIO', 'FEBBRAIO', 'MARZO', 'APRILE'];
const LEGENDA_SCI = [
  [17, 'Extra - Dubbi - Altre Categorie (Specificare)'],
  [26, 'LEGENDA'],
  [27, 'Colonna B (Scuola Sci)'],
  [28, 'Inserire tutte le lezioni di Fondo (No Biathlon/Telemark)'],
  [30, 'Colonna N - O (Lingua - Richieste)'],
  [31, 'Inserire quante delle lezioni in colonna B (Scuola Sci) soddisfino i requisiti di Tedesco e Richieste'],
  [34, 'Il file deve essere possibilmente sempre aggiornato, termine massimo entro il giorno 5 del mese successivo']
];

// cfg: { name, season (es. "26-27"), start:'YYYY-MM-DD', end:'YYYY-MM-DD' }, rows: { 'YYYY-MM-DD': {b..o} }
export async function buildSciWorkbook(ExcelJS, cfg, rows) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Ora per ora'; wb.created = new Date();
  const ws = wb.addWorksheet(`Vale ore ${cfg.season}`, { views: [{ state: 'frozen', ySplit: 4 }] });
  ws.getCell('A1').value = 'Maestro:';
  ws.getCell('B1').value = `STAGIONE ${cfg.season}`; ws.getCell('B1').font = { bold: true }; ws.getCell('B1').alignment = { horizontal: 'center' };
  ws.mergeCells('B1:N1');
  ws.getCell('A2').value = cfg.name || ''; ws.getCell('A2').font = { bold: true }; ws.getCell('A2').alignment = { horizontal: 'center' };
  // intestazioni colonne, con raggruppamento su riga 2 e sottocategorie su riga 3
  let c = 2; // colonna B
  let i = 0;
  while (i < SCI_COLS.length) {
    const group = SCI_COLS[i].head2;
    let span = 1; while (i + span < SCI_COLS.length && SCI_COLS[i + span].head2 === group && SCI_COLS[i + span].head3) span++;
    const hasSub = SCI_COLS[i].head3;
    const cell = ws.getCell(2, c);
    cell.value = group; cell.alignment = { horizontal: 'center' };
    if (SCI_COLS[i].fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + SCI_COLS[i].fill } };
    if (span > 1) { ws.mergeCells(2, c, 2, c + span - 1); for (let k = 0; k < span; k++) ws.getCell(3, c + k).value = SCI_COLS[i + k].head3; }
    else if (!hasSub) ws.mergeCells(2, c, 3, c);
    i += span; c += span;
  }
  SCI_COLS.forEach((col, idx) => { ws.getCell(3, 2 + idx).alignment = { horizontal: 'center' }; });
  ws.getRow(2).font = { bold: false }; ws.getRow(3).alignment = { horizontal: 'center' };

  // righe dati raggruppate per mese
  const dates = dateRange(new Date(cfg.start + 'T00:00:00Z'), new Date(cfg.end + 'T00:00:00Z'));
  let r = 5; const monthTotals = []; let mi = 0;
  const grand = Object.fromEntries(SCI_COLS.map(c => [c.k, 0]));
  while (mi < dates.length) {
    const m0 = dates[mi].getUTCMonth();
    const first = r;
    const mtot = Object.fromEntries(SCI_COLS.map(c => [c.k, 0]));
    while (mi < dates.length && dates[mi].getUTCMonth() === m0) {
      const d = dates[mi], row = ws.getRow(r);
      row.getCell(1).value = d; row.getCell(1).numFmt = 'd" "mmm" "'; row.getCell(1).alignment = { horizontal: 'right' };
      const rec = rows[iso(d)];
      SCI_COLS.forEach((col, idx) => {
        const cell = row.getCell(2 + idx), v = rec ? rec[col.k] : null;
        if (v != null && v !== '') {
          if (col.text) cell.value = String(v);
          else { const n = r2(Number(v)) || 0; cell.value = n; mtot[col.k] += n; }
        }
      });
      r++; mi++;
    }
    const last = r - 1, tr = r;
    ws.getCell(tr, 1).value = SCI_MESI[monthTotals.length] || `MESE ${monthTotals.length + 1}`;
    SCI_COLS.forEach((col, idx) => {
      const cc = 2 + idx, L = colL(cc), cell = ws.getCell(tr, cc);
      if (col.text) { cell.value = '-'; }
      else { cell.value = F(`SUM(${L}${first}:${L}${last})`, r2(mtot[col.k])); grand[col.k] += mtot[col.k]; }
      cell.font = { bold: true }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4CCCC' } };
    });
    ws.getCell(tr, 1).font = { bold: true }; ws.getCell(tr, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4CCCC' } };
    ws.getCell(tr, 1).alignment = { horizontal: 'right' };
    monthTotals.push(tr);
    r = tr + 1;
  }
  ws.getCell(r, 1).value = 'Extra';
  // riga totali in cima (dopo aver calcolato le righe mese)
  ws.getCell('A4').value = 'Totali →'; ws.getCell('A4').font = { bold: true }; ws.getCell('A4').alignment = { horizontal: 'right' };
  SCI_COLS.forEach((col, idx) => {
    if (col.text || col.skipGrandTotal) return;
    const cc = 2 + idx, L = colL(cc);
    ws.getCell(4, cc).value = F(`SUM(${monthTotals.map(tr => L + tr).join(',')})`, r2(grand[col.k]));
    ws.getCell(4, cc).font = { bold: true };
  });
  // legenda, colonna Q, a righe fisse (indipendenti dai dati)
  LEGENDA_SCI.forEach(([row, text]) => { ws.getCell(row, 17).value = text; ws.mergeCells(row, 17, row, 20); ws.getCell(row, 17).alignment = { wrapText: true, vertical: 'top' }; });
  ws.getCell(26, 17).font = { bold: true };
  ws.getColumn(1).width = 10;
  SCI_COLS.forEach((c, idx) => ws.getColumn(2 + idx).width = 13);
  for (let k = 17; k <= 20; k++) ws.getColumn(k).width = 15;
  return wb.xlsx.writeBuffer();
}

/* ============================================================ RISTORANTE */
// cfg: { name, season, start, end, rate }, rows: { 'YYYY-MM-DD': {inizio, fine, note} }, payments: { 'YYYY-MM': 'YYYY-MM-DD' }
export async function buildRistoWorkbook(ExcelJS, cfg, rows, payments) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Ora per ora'; wb.created = new Date();
  const ws = wb.addWorksheet(cfg.name || 'Ristorante', { views: [{ state: 'frozen', ySplit: 2 }] });
  ws.getCell('A1').value = cfg.name || 'Ristorante'; ws.getCell('A1').font = { bold: true, size: 14 };
  ws.getCell('F1').value = r2(cfg.rate || 0); ws.getCell('F1').numFmt = EUR;
  const h = ws.getRow(2);
  h.values = ['Data', 'Inizio', 'Fine', 'Ore totali', '', 'Euro', '', 'Data di pagamento'];
  h.font = { bold: true };
  const dates = dateRange(new Date(cfg.start + 'T00:00:00Z'), new Date(cfg.end + 'T00:00:00Z'));
  let r = 3; let monthStart = r; let curMonth = dates.length ? dates[0].getUTCMonth() : null;
  let mOre = 0, mEuro = 0;
  dates.forEach((d, idx) => {
    if (d.getUTCMonth() !== curMonth) { monthStart = r; curMonth = d.getUTCMonth(); mOre = 0; mEuro = 0; }
    const row = ws.getRow(r), rec = rows[iso(d)] || {};
    row.getCell(1).value = d; row.getCell(1).numFmt = 'd/m/yyyy';
    if (rec.inizio != null && rec.inizio !== '') row.getCell(2).value = r2(rec.inizio);
    if (rec.fine != null && rec.fine !== '') row.getCell(3).value = r2(rec.fine);
    row.getCell(2).numFmt = row.getCell(3).numFmt = NUM;
    const ore = r2((rec.fine || 0) - (rec.inizio || 0)), euro = r2(ore * (cfg.rate || 0));
    mOre += ore; mEuro += euro;
    row.getCell(4).value = F(`C${r}-B${r}`, ore); row.getCell(4).numFmt = NUM;
    row.getCell(6).value = F(`D${r}*$F$1`, euro); row.getCell(6).numFmt = NUM;
    const isLastOfMonth = idx === dates.length - 1 || dates[idx + 1].getUTCMonth() !== curMonth;
    if (isLastOfMonth) {
      row.getCell(5).value = F(`SUM(D${monthStart}:D${r})`, r2(mOre)); row.getCell(5).numFmt = NUM; row.getCell(5).font = { bold: true };
      row.getCell(7).value = F(`SUM(F${monthStart}:F${r})`, r2(mEuro)); row.getCell(7).numFmt = NUM; row.getCell(7).font = { bold: true };
      const mkey = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}`;
      if (payments && payments[mkey]) { row.getCell(8).value = new Date(payments[mkey] + 'T00:00:00Z'); row.getCell(8).numFmt = 'd/m/yyyy'; }
    }
    r++;
  });
  ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].forEach((L, idx) => ws.getColumn(idx + 1).width = idx === 0 ? 13 : 12);
  return wb.xlsx.writeBuffer();
}

/* ============================================================ import (ricarica da PC) */
function plain(v) {
  if (v == null) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if ('result' in v) return plain(v.result);
    if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join('');
    if ('text' in v) return v.text;
    return null;
  }
  return v;
}
const numOf = v => { v = plain(v); if (typeof v === 'number') return isFinite(v) ? v : 0; if (typeof v === 'string') { const n = parseFloat(v.replace(',', '.')); return isFinite(n) ? n : 0; } return 0; };
function dateOf(v) {
  v = plain(v);
  if (v instanceof Date) return iso(v);
  if (typeof v === 'string') { const m = /^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/.exec(v.trim()); if (m) return `${m[3].length === 2 ? '20' + m[3] : m[3]}-${pad(+m[2])}-${pad(+m[1])}`; }
  return null;
}

export async function readSciWorkbook(ExcelJS, buffer) {
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buffer);
  const ws = wb.worksheets.find(w => /vale|sci|fondo/i.test(w.name)) || wb.worksheets[0];
  const rows = {}; let d = null, count = 0;
  for (let r = 5; r <= ws.rowCount; r++) {
    const dv = dateOf(ws.getCell(r, 1).value);
    const label = String(plain(ws.getCell(r, 1).value) || '').trim();
    if (!dv) { if (/^[A-ZÀ-ÜÀ-ÿ]{3,}$/.test(label) || label === 'Extra') continue; if (!label) continue; continue; }
    d = dv;
    const rec = {};
    SCI_COLS.forEach((col, idx) => {
      const v = plain(ws.getCell(r, 2 + idx).value);
      if (v == null || v === '') return;
      rec[col.k] = col.text ? String(v) : numOf(v);
    });
    if (Object.keys(rec).length) { rows[d] = rec; count++; }
  }
  return { rows, count };
}

export async function readRistoWorkbook(ExcelJS, buffer) {
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buffer);
  const ws = wb.worksheets.find(w => /paradiso|ristor/i.test(w.name)) || wb.worksheets[0];
  const rate = numOf(ws.getCell(1, 6).value) || null;
  const rows = {}, payments = {}; let count = 0;
  for (let r = 3; r <= ws.rowCount; r++) {
    const d = dateOf(ws.getCell(r, 1).value); if (!d) continue;
    const inizio = numOf(ws.getCell(r, 2).value), fine = numOf(ws.getCell(r, 3).value);
    const pay = ws.getCell(r, 8).value;
    if (pay) { const pd = dateOf(pay); if (pd) payments[d.slice(0, 7)] = pd; }
    if (inizio || fine) { rows[d] = { inizio: r2(inizio), fine: r2(fine) }; count++; }
  }
  return { rows, payments, rate, count };
}
