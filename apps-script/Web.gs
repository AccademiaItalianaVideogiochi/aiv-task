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
      connetti: () => webConnetti(q.codice, q.nome, q.da, q.a, q.motivo),
      scollega: () => webScollega(q.codice, q.nome, q.da, q.a, q.motivo),
      todo: () => webTodoLeggi(q.codice, q.nome),
      proposte: () => webProposte(q.codice, q.nome),
      salvaProposta: () => webSalvaProposta(q.codice, q.nome, q.riga, q.task, q.bozza),
      approva: () => webApprova(q.codice, q.nome, q.riga, q.task, q.bozza),
      todoSalva: () => webTodoSalva(q.codice, q.nome, q.id, q.lista),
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
      riga: i + 1, id: col.n >= 0 ? String(r[col.n]).trim() : '', task: String(r[col.task]).trim(), ms: col.msNome >= 0 ? String(r[col.msNome]) : '',
      chi: String(r[col.chi]), ini: iso_(aData_(r[col.ini]), tz), fine: iso_(aData_(r[col.fine]), tz),
      s1: r[col.s1] === true, s2: r[col.s2] === true, s3: r[col.s3] === true,
      msn: col.msn >= 0 ? String(r[col.msn]).trim() : '', prog: col.prog >= 0 ? String(r[col.prog]).trim() : '', mod: col.mod >= 0 ? String(r[col.mod]).trim() : ''
    });
  });
  const moduli = [...new Set(D.tasks.map(r => String(r[col.mod]).trim()).filter(Boolean))].sort();
  return {
    team: D.team, supervisori: SUPERVISORI, progetti: PROGETTI, moduli: moduli, oggi: iso_(new Date(), tz),
    milestones: D.ms.map(m => ({ n: m.n, nome: m.nome, ini: iso_(m.ini, tz), fine: iso_(m.fine, tz) })),
    tasks: tasks, connessioni: leggiConn_(D.ss)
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
// lo sprint si calcola con sprint_() di AIV_Task.gs (S01 dal 28/12/2026)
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

/* ---------- connessioni fra task (solo supervisori) ----------
   Tab "Connessioni": una riga per coppia di task e motivo. La coppia si salva
   sempre con il numero più basso per primo, così A-B e B-A sono lo stesso filo. */
const TAB_CONN = 'Connessioni';
function foglioConn_(ss) {
  let sh = ss.getSheetByName(TAB_CONN);
  if (!sh) {
    sh = ss.insertSheet(TAB_CONN);
    sh.getRange(1, 1, 1, 5).setValues([['Task #', 'Task #', 'Motivo', 'Creata da', 'Data']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function leggiConn_(ss) {
  const sh = ss.getSheetByName(TAB_CONN); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(r => String(r[0]).trim() && String(r[1]).trim() && String(r[2]).trim())
    .map(r => ({ da: String(r[0]).trim(), a: String(r[1]).trim(), motivo: String(r[2]).trim() }));
}
function coppia_(da, a) { const x = [String(da).trim(), String(a).trim()]; return Number(x[0]) <= Number(x[1]) ? x : [x[1], x[0]]; }
function supervisore_(codice, nome) {
  codiceOk_(codice);
  if (!SUPERVISORI.map(x => x.toLowerCase()).includes(String(nome).trim().toLowerCase()))
    throw new Error('Solo Daniele Fusetto e Andrea Morini possono collegare le task.');
}
function webConnetti(codice, nome, da, a, motivo) {
  supervisore_(codice, nome);
  const m = String(motivo || '').trim().slice(0, 60);
  if (!m) throw new Error('Scrivi il motivo del collegamento.');
  const [x, y] = coppia_(da, a);
  if (!x || !y || x === y) throw new Error('Scegli due task diverse.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const D = dati_(), ids = new Set(D.tasks.map(r => String(r[D.col.n]).trim()));
    if (!ids.has(x) || !ids.has(y)) throw new Error('Una delle due task non è più nel foglio: ricarica la pagina.');
    const sh = foglioConn_(D.ss);
    if (!leggiConn_(D.ss).some(c => c.da === x && c.a === y && c.motivo.toLowerCase() === m.toLowerCase()))
      sh.appendRow([x, y, m, String(nome).trim(), new Date()]);
    return leggiConn_(D.ss);
  } finally { lock.releaseLock(); }
}
function webScollega(codice, nome, da, a, motivo) {
  supervisore_(codice, nome);
  const [x, y] = coppia_(da, a), m = String(motivo || '').trim().toLowerCase();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(TAB_CONN);
    if (sh && sh.getLastRow() > 1) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      for (let i = v.length - 1; i >= 0; i--)
        if (String(v[i][0]).trim() === x && String(v[i][1]).trim() === y && (!m || String(v[i][2]).trim().toLowerCase() === m)) sh.deleteRow(i + 2);
    }
    return leggiConn_(ss);
  } finally { lock.releaseLock(); }
}

/* ---------- to-do personali ----------
   Fuori dal foglio: stanno nelle proprietà dello script, una voce per persona e task
   ("todo|nome|numero task"). Il team non le vede nel foglio e la pagina mostra a
   ciascuno solo le proprie. */
const PREF_TODO = 'todo|';
function personaTodo_(codice, nome) {
  codiceOk_(codice);
  const n = String(nome || '').trim();
  if (!dati_().team.some(x => x.toLowerCase() === n.toLowerCase())) throw new Error('Nome non presente nel tab Team.');
  return PREF_TODO + n.toLowerCase() + '|';
}
function webTodoLeggi(codice, nome) {
  const pre = personaTodo_(codice, nome), tutte = PropertiesService.getScriptProperties().getProperties(), out = {};
  Object.keys(tutte).forEach(k => { if (k.indexOf(pre) === 0) { try { out[k.slice(pre.length)] = JSON.parse(tutte[k]); } catch (e) {} } });
  return out;
}
function webTodoSalva(codice, nome, id, lista) {
  const pre = personaTodo_(codice, nome), tid = String(id || '').trim();
  if (!/^\d+$/.test(tid)) throw new Error('Task non valida.');
  const pulita = (Array.isArray(lista) ? lista : []).slice(0, 60)
    .map(x => ({ id: String(x.id || '').slice(0, 20), t: String(x.t || '').trim().slice(0, 300), f: x.f === true }))
    .filter(x => x.t);
  const p = PropertiesService.getScriptProperties();
  if (!pulita.length) p.deleteProperty(pre + tid);
  else {
    const v = JSON.stringify(pulita);
    if (v.length > 8500) throw new Error('La lista è troppo lunga: togli qualche voce conclusa.');
    p.setProperty(pre + tid, v);
  }
  return pulita;
}

/* ---------- proposte del tab "Nuova task" (solo supervisori) ---------- */
function webProposte(codice, nome) {
  supervisore_(codice, nome);
  const D = dati_(), sh = D.ss.getSheetByName(TAB_NUOVE), last = sh.getLastRow();
  if (last < 2) return [];
  const out = [];
  sh.getRange(2, 1, last - 1, NCOL).getValues().forEach((r, i) => {
    const t = String(r[N.task - 1]).trim(); if (!t) return;
    out.push({ riga: i + 2, task: t, chi: String(r[N.chi - 1]).split(',').map(x => x.trim()).filter(Boolean),
      ini: iso_(aData_(r[N.ini - 1]), D.tz), fine: iso_(aData_(r[N.fine - 1]), D.tz),
      ms: String(r[N.ms - 1]).trim(), prog: String(r[N.prog - 1]).trim(), mod: String(r[N.mod - 1]).trim(),
      note: String(r[N.note - 1]).trim(), stato: String(r[N.stato - 1]).trim(), consigli: String(r[N.consigli - 1]).trim() });
  });
  return out;
}
// controlla che la riga del tab "Nuova task" sia ancora quella della proposta
function rigaProposta_(D, riga, task) {
  const sh = D.ss.getSheetByName(TAB_NUOVE);
  if (!(riga >= 2) || String(sh.getRange(riga, N.task).getValue()).trim() !== String(task).trim())
    throw new Error('La proposta è cambiata nel foglio: ricarica le proposte.');
  return sh;
}
function webSalvaProposta(codice, nome, riga, task, bozza) {
  supervisore_(codice, nome);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const D = dati_(), sh = rigaProposta_(D, riga, task);
    const r = rigaDaBozza_(bozza), b = [];
    const esito = valuta_(r, b, D);
    sh.getRange(riga, 1, 1, NCOL).setValues([r]).setBackgrounds([b]);
    return { err: esito.err, cons: esito.cons, stato: r[N.stato - 1], ms: r[N.ms - 1], prog: r[N.prog - 1], mod: r[N.mod - 1] };
  } finally { lock.releaseLock(); }
}
// approva: la proposta passa in fondo a "Task 2027" con il numero successivo, come "2. Aggiungi le task pronte"
function webApprova(codice, nome, riga, task, bozza) {
  supervisore_(codice, nome);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const D = dati_(), sh = rigaProposta_(D, riga, task);
    const r = rigaDaBozza_(bozza), b = [];
    const esito = valuta_(r, b, D);
    if (esito.err.length) { sh.getRange(riga, 1, 1, NCOL).setValues([r]).setBackgrounds([b]); return { ok: false, err: esito.err, cons: esito.cons }; }
    const ms = D.ms.find(m => m.nome === String(r[N.ms - 1]).trim());
    const n = D.tasks.reduce((mx, x) => Math.max(mx, Number(x[D.col.n]) || 0), 0) + 1;
    const ini = aData_(r[N.ini - 1]), fine = aData_(r[N.fine - 1]);
    const nuova = new Array(D.h.length).fill('');
    nuova[D.col.n] = n;
    nuova[D.col.task] = String(r[N.task - 1]).trim();
    nuova[D.col.prog] = r[N.prog - 1];
    nuova[D.col.mod] = r[N.mod - 1];
    nuova[D.col.msn] = ms ? ms.n : '';
    nuova[D.col.chi] = String(r[N.chi - 1]).split(',').map(x => x.trim()).filter(Boolean).join(', ');
    nuova[D.col.ini] = ini;
    nuova[D.col.fine] = fine;
    nuova[D.col.sprint] = sprint_(ini);
    nuova[D.col.rif] = ['Approvata da ' + String(nome).trim() + ' (app) il ' + fmt_(new Date(), D.tz), String(r[N.note - 1]).trim()].filter(Boolean).join(' · ');
    [D.col.s1, D.col.s2, D.col.s3].forEach(k => { if (k >= 0) nuova[k] = false; });
    const primo = D.ultima + 2, mc = D.col.msNome;   // la colonna Milestone è una formula: non si scrive
    if (mc > 0) D.t.getRange(primo, 1, 1, mc).setValues([nuova.slice(0, mc)]);
    if (mc >= 0 && mc < D.h.length - 1) D.t.getRange(primo, mc + 2, 1, D.h.length - mc - 1).setValues([nuova.slice(mc + 1)]);
    if (mc < 0) D.t.getRange(primo, 1, 1, D.h.length).setValues([nuova]);
    D.t.getRange(primo, D.col.ini + 1, 1, 2).setNumberFormat('dd/mm/yyyy');
    sh.getRange(riga, 1, 1, NCOL).clearContent().setBackground(null);
    return { ok: true, n: n, cons: esito.cons };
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
