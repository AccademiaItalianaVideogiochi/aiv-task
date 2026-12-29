/**
 * AIV Task - pagina web per il team
 * Gira con l'account di chi l'ha pubblicata: i colleghi non autorizzano nulla.
 * Codice di accesso: Impostazioni progetto -> Proprietà script -> CODICE_TEAM
 */

const PROGETTI = ['Comunicazione', 'Operatività', 'Prodotto', 'Strategia'];
// possono aggiornare lo stato di qualsiasi task, oltre agli assegnatari
const SUPERVISORI = ['Daniele Fusetto', 'Andrea Morini'];

function doGet() {
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif">La pagina AIV Task si apre dal link di invito fissato su Discord.</p>')
    .setTitle('AIV Task');
}

/* chiamate dalla pagina su GitHub Pages: corpo JSON {azione, codice, ...} inviato come text/plain */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const azioni = {
      dati: () => webDati(q.codice),
      tutto: () => webTutto(q.codice),
      mie: () => webMieTask(q.codice, q.nome),
      stato: () => webStato(q.codice, q.nome, q.riga, q.task, q.campo, q.valore),
      assegna: () => webAssegna(q.codice, q.nome, q.riga, q.task, q.chi),
      elimina: () => webElimina(q.codice, q.nome, q.riga, q.task),
      modifica: () => webModifica(q.codice, q.nome, q.riga, q.task, q.campi),
      controlla: () => webControlla(q.codice, q.bozza),
      proponi: () => webProponi(q.codice, q.bozza, q.nome)
    };
    if (!azioni[q.azione]) throw new Error('Azione sconosciuta.');
    out = { ok: true, dati: azioni[q.azione]() };
  } catch (err) {
    out = { ok: false, errore: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function codiceOk_(codice) {
  const atteso = PropertiesService.getScriptProperties().getProperty('CODICE_TEAM');
  if (atteso && String(codice || '').trim() !== atteso) throw new Error('Codice di accesso non valido.');
}

function iso_(d, tz) { return d ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : ''; }

/* dati per costruire la pagina */
function webDati(codice) {
  codiceOk_(codice);
  const D = dati_();
  const moduli = [...new Set(D.tasks.map(r => String(r[D.col.mod]).trim()).filter(Boolean))].sort();
  return {
    team: D.team,
    milestones: D.ms.map(m => ({ n: m.n, nome: m.nome, fine: iso_(m.fine, D.tz) })),
    progetti: PROGETTI,
    moduli: moduli,
    oggi: iso_(new Date(), D.tz)
  };
}

/* tutto in una sola chiamata: dati della pagina + tutte le task, per vista personale e mensile */
function webTutto(codice) {
  codiceOk_(codice);
  const D = dati_(), col = D.col, tz = D.tz;
  const v = D.t.getDataRange().getValues();
  const tasks = [];
  v.forEach((r, i) => {
    if (i === 0 || String(r[col.task]).trim() === '') return;
    tasks.push({
      riga: i + 1, task: String(r[col.task]).trim(), ms: col.msNome >= 0 ? String(r[col.msNome]) : '',
      chi: String(r[col.chi]), ini: iso_(aData_(r[col.ini]), tz), fine: iso_(aData_(r[col.fine]), tz),
      s1: r[col.s1] === true, s2: r[col.s2] === true, s3: r[col.s3] === true,
      msn: col.msn >= 0 ? String(r[col.msn]).trim() : '', prog: col.prog >= 0 ? String(r[col.prog]).trim() : '', mod: col.mod >= 0 ? String(r[col.mod]).trim() : ''
    });
  });
  const moduli = [...new Set(D.tasks.map(r => String(r[col.mod]).trim()).filter(Boolean))].sort();
  return {
    team: D.team, supervisori: SUPERVISORI, progetti: PROGETTI, moduli: moduli, oggi: iso_(new Date(), tz),
    milestones: D.ms.map(m => ({ n: m.n, nome: m.nome, ini: iso_(m.ini, tz), fine: iso_(m.fine, tz) })),
    tasks: tasks
  };
}

/* task assegnate a una persona */
function webMieTask(codice, nome) {
  codiceOk_(codice);
  const D = dati_(), col = D.col;
  const v = D.t.getDataRange().getValues();
  const io = String(nome || '').trim().toLowerCase();
  const out = [];
  v.forEach((r, i) => {
    if (i === 0 || String(r[col.task]).trim() === '') return;
    const chi = String(r[col.chi]).split(',').map(s => s.trim().toLowerCase());
    if (!chi.includes(io)) return;
    out.push({
      riga: i + 1, task: String(r[col.task]).trim(), ms: col.msNome >= 0 ? String(r[col.msNome]) : '',
      chi: String(r[col.chi]), ini: iso_(aData_(r[col.ini]), D.tz), fine: iso_(aData_(r[col.fine]), D.tz),
      s1: r[col.s1] === true, s2: r[col.s2] === true, s3: r[col.s3] === true,
      msn: col.msn >= 0 ? String(r[col.msn]).trim() : '', prog: col.prog >= 0 ? String(r[col.prog]).trim() : '', mod: col.mod >= 0 ? String(r[col.mod]).trim() : ''
    });
  });
  return out;
}

/* spunta o toglie Iniziato / In progress / Concluso */
function webStato(codice, nome, riga, task, campo, valore) {
  codiceOk_(codice);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const D = dati_(), col = D.col;
    const k = { s1: col.s1, s2: col.s2, s3: col.s3 }[campo];
    if (k === undefined || k < 0) throw new Error('Stato sconosciuto.');
    const r = D.t.getRange(riga, 1, 1, D.h.length).getValues()[0];
    if (String(r[col.task]).trim() !== String(task).trim()) throw new Error('La task è stata spostata nel foglio: ricarica la pagina.');
    const chi = String(r[col.chi]).split(',').map(s => s.trim().toLowerCase());
    const io = String(nome).trim().toLowerCase();
    const sup = SUPERVISORI.map(x => x.toLowerCase()).includes(io);
    if (!sup && !chi.includes(io)) throw new Error('Questa task non è assegnata a te.');
    D.t.getRange(riga, k + 1).setValue(!!valore);
    return true;
  } finally { lock.releaseLock(); }
}

/* solo supervisori: controlla che la riga sia ancora quella della task */
function rigaSupervisore_(codice, nome, riga, task) {
  codiceOk_(codice);
  if (!SUPERVISORI.map(x => x.toLowerCase()).includes(String(nome).trim().toLowerCase()))
    throw new Error('Solo Daniele Fusetto e Andrea Morini possono spostare o eliminare le task.');
  const D = dati_();
  const r = D.t.getRange(riga, 1, 1, D.h.length).getValues()[0];
  if (String(r[D.col.task]).trim() !== String(task).trim()) throw new Error('La task è stata spostata nel foglio: ricarica la pagina.');
  return D;
}

/* cambia gli assegnatari di una task */
function webAssegna(codice, nome, riga, task, chi) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const D = rigaSupervisore_(codice, nome, riga, task);
    const team = D.team.map(x => x.toLowerCase());
    const lista = [...new Set((chi || []).map(x => String(x).trim()).filter(Boolean))];
    if (!lista.length) throw new Error('Scegli almeno una persona.');
    const fuori = lista.filter(x => !team.includes(x.toLowerCase()));
    if (fuori.length) throw new Error('Non sono nel tab Team: ' + fuori.join(', '));
    D.t.getRange(riga, D.col.chi + 1).setValue(lista.join(', '));
    return lista.join(', ');
  } finally { lock.releaseLock(); }
}

/* elimina la riga della task dal foglio */
function webElimina(codice, nome, riga, task) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const D = rigaSupervisore_(codice, nome, riga, task);
    D.t.deleteRow(riga);
    return true;
  } finally { lock.releaseLock(); }
}

/* modifica nome, date e milestone di una task (solo supervisori) */
const INIZIO_SPRINT = new Date(2026, 11, 28);   // S01 parte lunedì 28/12/2026, sprint di 2 settimane
function sprint_(d) {
  if (d < INIZIO_SPRINT) return 'S00';
  return 'S' + String(Math.floor((d - INIZIO_SPRINT) / 864e5 / 14) + 1).padStart(2, '0');
}
function webModifica(codice, nome, riga, task, campi) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const D = rigaSupervisore_(codice, nome, riga, task), col = D.col, c = campi || {};
    const titolo = String(c.task || '').trim();
    if (!titolo) throw new Error('Il nome della task non può essere vuoto.');
    const data = s => { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); if (!m) throw new Error('Data non valida: ' + s); return new Date(+m[1], +m[2] - 1, +m[3]); };
    const ini = data(c.ini), fine = data(c.fine);
    if (fine < ini) throw new Error('La scadenza viene prima dell\'inizio.');
    const msn = String(c.msn || '').trim();
    if (msn && !D.ms.some(m => String(m.n) === msn)) throw new Error('Milestone #' + msn + ' non trovata nel tab Milestones.');
    D.t.getRange(riga, col.task + 1).setValue(titolo);
    D.t.getRange(riga, col.ini + 1).setValue(ini);
    D.t.getRange(riga, col.fine + 1).setValue(fine);
    if (col.msn >= 0) D.t.getRange(riga, col.msn + 1).setValue(msn);
    if (col.sprint >= 0) D.t.getRange(riga, col.sprint + 1).setValue(sprint_(ini));
    const ms = D.ms.find(m => String(m.n) === msn);
    return { task: titolo, ini: iso_(ini, D.tz), fine: iso_(fine, D.tz), msn: msn, ms: ms ? ms.nome : '' };
  } finally { lock.releaseLock(); }
}

function rigaDaBozza_(b) {
  const r = new Array(NCOL).fill('');
  r[N.task - 1] = String(b.task || '').trim();
  r[N.chi - 1] = (b.chi || []).join(', ');
  r[N.ini - 1] = b.ini ? new Date(b.ini + 'T12:00:00') : '';
  r[N.fine - 1] = b.fine ? new Date(b.fine + 'T12:00:00') : '';
  r[N.ms - 1] = b.ms || '';
  r[N.prog - 1] = b.prog || '';
  r[N.mod - 1] = b.mod || '';
  r[N.note - 1] = b.note || '';
  return r;
}

/* controllo con i suggerimenti dello script, senza scrivere nulla */
function webControlla(codice, bozza) {
  codiceOk_(codice);
  const D = dati_(), r = rigaDaBozza_(bozza);
  const esito = valuta_(r, [], D);
  return { err: esito.err, cons: esito.cons, ms: r[N.ms - 1], prog: r[N.prog - 1], mod: r[N.mod - 1] };
}

/* la proposta va nel tab "Nuova task": la approva Daniele con "2. Aggiungi le task pronte" */
function webProponi(codice, bozza, nome) {
  codiceOk_(codice);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const D = dati_(), sh = D.ss.getSheetByName(TAB_NUOVE);
    const r = rigaDaBozza_(bozza);
    const firma = 'Proposta da ' + String(nome || 'team').trim() + ' (app)';
    r[N.note - 1] = [firma, String(r[N.note - 1]).trim()].filter(Boolean).join(' · ');
    const b = [];
    const esito = valuta_(r, b, D);
    if (esito.err.length) return { ok: false, err: esito.err };
    // prima riga libera del tab
    const col = sh.getRange(2, N.task, Math.max(1, sh.getMaxRows() - 1), 1).getValues();
    let libera = col.findIndex(x => String(x[0]).trim() === '');
    if (libera < 0) { sh.insertRowsAfter(sh.getMaxRows(), 10); libera = col.length; }
    const riga = libera + 2;
    sh.getRange(riga, 1, 1, NCOL).setValues([r]).setBackgrounds([b]);
    return { ok: true, cons: esito.cons };
  } finally { lock.releaseLock(); }
}
