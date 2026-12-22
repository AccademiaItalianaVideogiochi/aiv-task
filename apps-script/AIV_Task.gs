/** @OnlyCurrentDoc */
/**
 * AIV | Task Management 2027 - inserimento guidato delle nuove task
 *
 * Menu "AIV Task" (compare in alto quando apri il foglio):
 *   1. Controlla le nuove task  -> legge il tab "Nuova task", segnala gli errori
 *                                  e suggerisce milestone, progetto e modulo (in giallo)
 *   2. Aggiungi le task pronte  -> sposta in fondo a "Task 2027" le righe con Stato "Pronta"
 *
 * Il tab "Task 2027" non va toccato a mano per le nuove task: numero, sprint,
 * nome della milestone e caselle di stato li compila lo script.
 */

const TAB_TASK = 'Task 2027';
const TAB_NUOVE = 'Nuova task';
const TAB_MS = 'Milestones';
const TAB_TEAM = 'Team';
const SPRINT_0 = new Date(2026, 11, 28); // lunedì 28/12/2026: inizio dello sprint S01
const GIALLO = '#fff2cc', ROSSO = '#f4cccc', VERDE = '#d9ead3';

// colonne del tab "Nuova task" (A = 1)
const N = { task: 1, chi: 2, ini: 3, fine: 4, ms: 5, prog: 6, mod: 7, note: 8, stato: 9, consigli: 10 };
const NCOL = 10;

const MESI = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio',
  'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'];
const VUOTE = new Set(['della', 'delle', 'dello', 'degli', 'alla', 'alle', 'allo', 'dalla', 'dalle',
  'nella', 'nelle', 'sulla', 'sulle', 'come', 'anche', 'open', 'task', 'season']);

function onOpen() {
  SpreadsheetApp.getUi().createMenu('AIV Task')
    .addItem('1. Controlla le nuove task', 'controllaNuove')
    .addItem('2. Aggiungi le task pronte', 'aggiungiPronte')
    .addToUi();
}

/* se modifichi una riga già controllata, va ricontrollata prima di aggiungerla */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== TAB_NUOVE || e.range.getRow() < 2 || e.range.getColumn() > N.note) return;
  const righe = e.range.getNumRows();
  const stati = sh.getRange(e.range.getRow(), N.stato, righe, 1);
  const v = stati.getValues().map(r => [r[0] === 'Pronta' || r[0] === 'Da correggere' ? 'Da ricontrollare' : r[0]]);
  stati.setValues(v);
}

/* ---------- lettura dei dati ---------- */

function dati_() {
  const ss = SpreadsheetApp.getActive();
  const t = ss.getSheetByName(TAB_TASK);
  const v = t.getDataRange().getValues();
  const h = v[0].map(x => String(x).trim());
  const c = nome => h.indexOf(nome);
  const col = {
    n: c('#'), task: c('Task'), prog: c('Progetto'), mod: c('Modulo'), msn: c('Milestone #'),
    msNome: c('Milestone'), chi: c('Assegnatari (proposta)'), ini: c('Inizio'), fine: c('Scadenza'),
    sprint: c('Sprint'), rif: c('Riferimento'), s1: c('Iniziato'), s2: c('In progress'), s3: c('Concluso')
  };
  let ultima = 0;
  v.forEach((r, i) => { if (i > 0 && String(r[col.task]).trim() !== '') ultima = i; });
  const tasks = v.slice(1).filter(r => String(r[col.task]).trim() !== '');
  const ms = ss.getSheetByName(TAB_MS).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim() !== '')
    .map(r => ({ n: Number(r[0]), nome: String(r[1]).trim(), ini: aData_(r[2]), fine: aData_(r[3]) }));
  const tm = ss.getSheetByName(TAB_TEAM);
  const team = tm ? tm.getRange('A2:A').getValues().map(r => String(r[0]).trim()).filter(Boolean) : [];
  return { ss, t, h, col, tasks, ultima, ms, team, tz: ss.getSpreadsheetTimeZone() };
}

/* legge una data: cella data, "gg/mm/aaaa" oppure testi come "25 - 31 gennaio 2027" (vale l'ultima data) */
function aData_(x) {
  if (x instanceof Date && !isNaN(x)) return x;
  const s = String(x || '').toLowerCase();
  let m = s.match(/\d{1,2}\/\d{1,2}\/\d{4}/g);
  if (m) { const p = m[m.length - 1].split('/'); return new Date(+p[2], +p[1] - 1, +p[0]); }
  const tutte = [];
  const re = /(\d{1,2})\s+([a-zà]+)\s+(\d{4})/g;
  while ((m = re.exec(s)) !== null) tutte.push(m);
  if (tutte.length) {
    const u = tutte[tutte.length - 1], k = MESI.indexOf(u[2]);
    if (k >= 0) return new Date(+u[3], k, +u[1]);
  }
  return null;
}

function parole_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .split(/[^a-z0-9]+/).filter(w => w.length >= 4 && !VUOTE.has(w));
}

function prefisso_(s) {
  const i = String(s).indexOf('|');
  return i > 0 ? String(s).slice(0, i).trim().toLowerCase() : '';
}

function piuFrequente_(lista) {
  const conta = {}; let best = null;
  lista.filter(x => x !== '' && x !== null && x !== undefined).forEach(x => {
    conta[x] = (conta[x] || 0) + 1;
    if (best === null || conta[x] > conta[best]) best = x;
  });
  return best;
}

/* task già presenti che somigliano a quella nuova: prima per prefisso ("Day One 13 Febbraio | ..."), poi per parole in comune */
function simili_(testo, D) {
  const col = D.col, pre = prefisso_(testo);
  if (pre) {
    const l = D.tasks.filter(r => prefisso_(r[col.task]) === pre);
    if (l.length) return { righe: l, motivo: 'come le altre task "' + pre + '"' };
  }
  const pw = new Set(parole_(testo));
  if (!pw.size) return { righe: [], motivo: '' };
  const punti = D.tasks.map(r => {
    const w = parole_(r[col.task]);
    const comuni = w.filter(x => pw.has(x)).length;
    return { r, s: comuni / Math.max(1, Math.min(w.length, pw.size)) };
  }).filter(x => x.s >= 0.5).sort((a, b) => b.s - a.s).slice(0, 5);
  return { righe: punti.map(x => x.r), motivo: 'come task simili già nel foglio' };
}

/* milestone più adatta per parole del nome e per date */
function milestonePerDate_(testo, ini, fine, D) {
  const pw = new Set(parole_(testo));
  let best = null;
  D.ms.forEach(m => {
    const comuni = parole_(m.nome).filter(w => pw.has(w)).length;
    if (!comuni) return; // serve almeno una parola in comune con il nome della milestone
    let s = comuni * 2;
    if (m.fine && fine) {
      const gg = (m.fine - fine) / 864e5;
      if (gg >= 0 && gg <= 45) s += 2; else if (gg >= -7 && gg < 0) s += 1;
    }
    if (m.ini && m.fine && ini && ini >= m.ini && ini <= m.fine) s += 1;
    if (!best || s > best.s) best = { m, s };
  });
  return best && best.s >= 3 ? best.m : null;
}

function fmt_(d, tz) { return Utilities.formatDate(d, tz, 'dd/MM/yyyy'); }
function venerdi_(d) { const x = new Date(d); while (x.getDay() !== 5) x.setDate(x.getDate() - 1); return x; }
function sprint_(d) {
  if (!d || d < SPRINT_0) return 'S00';
  const s = Math.floor((d - SPRINT_0) / 864e5 / 14) + 1;
  return 'S' + ('0' + s).slice(-2);
}

/* valuta una riga del tab "Nuova task" (array di 10 valori): segna errori e consigli,
   riempie i campi vuoti con i suggerimenti. b = colori delle celle (si può passare un array vuoto). */
function valuta_(r, b, D) {
  const msPerNome = new Map(D.ms.map(m => [m.nome, m]));
  const esistenti = new Set(D.tasks.map(x => String(x[D.col.task]).trim().toLowerCase()));
  const team = new Set(D.team.map(s => s.toLowerCase()));
  for (let k = 0; k < NCOL; k++) b[k] = null;
  const err = [], cons = [];
  const testo = String(r[N.task - 1]).trim();
  const ini = aData_(r[N.ini - 1]), fine = aData_(r[N.fine - 1]);
  const chi = String(r[N.chi - 1]).split(',').map(s => s.trim()).filter(Boolean);

  // campi obbligatori
  if (!testo) err.push('manca il nome della task');
  if (!chi.length) { err.push('mancano gli assegnatari'); b[N.chi - 1] = ROSSO; }
  if (!ini) { err.push('manca la data di inizio'); b[N.ini - 1] = ROSSO; }
  if (!fine) { err.push('manca la scadenza'); b[N.fine - 1] = ROSSO; }
  if (ini && fine && fine < ini) { err.push("la scadenza viene prima dell'inizio"); b[N.fine - 1] = ROSSO; }

  // controlli e consigli
  if (testo && esistenti.has(testo.toLowerCase())) cons.push('esiste già una task con questo nome in "' + TAB_TASK + '"');
  const ignoti = team.size ? chi.filter(n => !team.has(n.toLowerCase())) : [];
  if (ignoti.length) { cons.push('non trovo nel tab Team: ' + ignoti.join(', ') + ' (controlla come sono scritti)'); b[N.chi - 1] = b[N.chi - 1] || GIALLO; }
  if (fine && (fine.getDay() === 0 || fine.getDay() === 6))
    cons.push('la scadenza cade di ' + (fine.getDay() === 0 ? 'domenica' : 'sabato') + ': valuta venerdì ' + fmt_(venerdi_(fine), D.tz));

  const sim = simili_(testo, D);

  // milestone
  const msScelta = String(r[N.ms - 1]).trim();
  let ms = msPerNome.get(msScelta);
  if (!msScelta) {
    const daSimili = piuFrequente_(sim.righe.map(x => x[D.col.msn]));
    const perSimili = daSimili !== null ? D.ms.find(m => m.n === Number(daSimili)) : null;
    ms = perSimili || milestonePerDate_(testo, ini, fine, D);
    if (ms) {
      r[N.ms - 1] = ms.nome; b[N.ms - 1] = GIALLO;
      cons.push('milestone suggerita: #' + ms.n + ' ' + ms.nome + (perSimili ? ' (' + sim.motivo + ')' : ' (per date e parole del nome)'));
    } else cons.push('nessuna milestone adatta trovata: scegline una dal menu o lasciala vuota');
  } else if (!ms) { err.push('la milestone scelta non è nel tab Milestones'); b[N.ms - 1] = ROSSO; }
  if (ms && ms.fine && fine && fine > ms.fine)
    cons.push('la scadenza è dopo la deadline della milestone #' + ms.n + ' (' + fmt_(ms.fine, D.tz) + ')');

  // progetto e modulo
  if (!String(r[N.prog - 1]).trim()) {
    const p = piuFrequente_(sim.righe.map(x => x[D.col.prog]));
    if (p) { r[N.prog - 1] = p; b[N.prog - 1] = GIALLO; cons.push('progetto suggerito: ' + p); }
  }
  if (!String(r[N.mod - 1]).trim()) {
    const m = piuFrequente_(sim.righe.map(x => x[D.col.mod]));
    if (m) { r[N.mod - 1] = m; b[N.mod - 1] = GIALLO; cons.push('modulo suggerito: ' + m); }
  }

  r[N.stato - 1] = err.length ? 'Da correggere' : 'Pronta';
  r[N.consigli - 1] = err.map(e => '✖ ' + e).concat(cons.map(c => '• ' + c)).join('\n');
  b[N.stato - 1] = err.length ? ROSSO : VERDE;
  return { err, cons };
}

/* ---------- 1. controllo ---------- */

function controllaNuove() {
  const D = dati_(), sh = D.ss.getSheetByName(TAB_NUOVE);
  const last = sh.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert('Nel tab "' + TAB_NUOVE + '" non ci sono task da controllare.'); return; }
  const rng = sh.getRange(2, 1, last - 1, NCOL), v = rng.getValues(), bg = rng.getBackgrounds();
  let pronte = 0, daCorreggere = 0;

  v.forEach((r, i) => {
    if (!String(r[N.task - 1]).trim()) return;
    const b = bg[i];
    const esito = valuta_(r, b, D);
    if (esito.err.length) daCorreggere++; else pronte++;
  });

  rng.setValues(v);
  rng.setBackgrounds(bg);
  D.ss.toast(pronte + ' pronte, ' + daCorreggere + ' da correggere. In giallo i suggerimenti: cambiali se non vanno bene, poi usa "2. Aggiungi le task pronte".', 'AIV Task', 10);
}

/* ---------- 2. inserimento ---------- */

function aggiungiPronte() {
  const D = dati_(), sh = D.ss.getSheetByName(TAB_NUOVE);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 1, last - 1, NCOL), v = rng.getValues();
  const msPerNome = new Map(D.ms.map(m => [m.nome, m]));
  let n = D.tasks.reduce((mx, r) => Math.max(mx, Number(r[D.col.n]) || 0), 0);
  const autore = Session.getActiveUser().getEmail() || 'team';
  const oggi = fmt_(new Date(), D.tz);
  const nuove = [], righeFatte = [];

  v.forEach((r, i) => {
    if (r[N.stato - 1] !== 'Pronta' || String(r[N.task - 1]).trim() === '') return;
    const ini = aData_(r[N.ini - 1]), fine = aData_(r[N.fine - 1]);
    const ms = msPerNome.get(String(r[N.ms - 1]).trim());
    n++;
    const riga = new Array(D.h.length).fill('');
    riga[D.col.n] = n;
    riga[D.col.task] = String(r[N.task - 1]).trim();
    riga[D.col.prog] = r[N.prog - 1];
    riga[D.col.mod] = r[N.mod - 1];
    riga[D.col.msn] = ms ? ms.n : '';
    riga[D.col.chi] = String(r[N.chi - 1]).split(',').map(s => s.trim()).filter(Boolean).join(', ');
    riga[D.col.ini] = ini;
    riga[D.col.fine] = fine;
    riga[D.col.sprint] = sprint_(ini);
    riga[D.col.rif] = ['Inserita da ' + autore + ' il ' + oggi, String(r[N.note - 1]).trim()].filter(Boolean).join(' · ');
    [D.col.s1, D.col.s2, D.col.s3].forEach(k => { if (k >= 0) riga[k] = false; });
    nuove.push(riga);
    righeFatte.push(i + 2);
  });

  if (!nuove.length) { SpreadsheetApp.getUi().alert('Nessuna task con Stato "Pronta". Usa prima "1. Controlla le nuove task".'); return; }

  const primo = D.ultima + 2; // prima riga libera dopo l'ultima task
  const mc = D.col.msNome;    // la colonna Milestone si compila da sola (formula): non va scritta
  if (mc >= 0) {
    if (mc > 0) D.t.getRange(primo, 1, nuove.length, mc).setValues(nuove.map(r => r.slice(0, mc)));
    if (mc < D.h.length - 1) D.t.getRange(primo, mc + 2, nuove.length, D.h.length - mc - 1).setValues(nuove.map(r => r.slice(mc + 1)));
  } else {
    D.t.getRange(primo, 1, nuove.length, D.h.length).setValues(nuove);
  }
  D.t.getRange(primo, D.col.ini + 1, nuove.length, 1).setNumberFormat('dd/mm/yyyy');
  D.t.getRange(primo, D.col.fine + 1, nuove.length, 1).setNumberFormat('dd/mm/yyyy');

  // svuota le righe inserite nel tab "Nuova task" (menu a tendina e formati restano)
  righeFatte.forEach(r => sh.getRange(r, 1, 1, NCOL).clearContent().setBackground(null));
  D.ss.toast(nuove.length + (nuove.length === 1 ? ' task aggiunta' : ' task aggiunte') + ' in fondo a "' + TAB_TASK + '".', 'AIV Task', 8);
}
