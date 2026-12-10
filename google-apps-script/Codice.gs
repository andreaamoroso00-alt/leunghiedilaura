/**
 * Le unghie di Laura – collegamento tra il sito e Google Fogli.
 *
 * Cosa fa:
 *  - legge dal foglio "Disponibilità" gli orari liberi e li passa al calendario del sito;
 *  - quando una cliente prenota, segna l'orario come "prenotato" (così sparisce dal sito),
 *    salva la richiesta nel foglio "Prenotazioni" e manda due email dal Gmail di chi
 *    ha pubblicato lo script: una a Laura e una di riepilogo alla cliente.
 *
 * Il foglio resta privato: il sito riceve solo giorni e orari liberi, mai i dati delle clienti.
 * Istruzioni passo passo: vedi ISTRUZIONI.md nella stessa cartella.
 */

const FOGLIO_ORARI = 'Disponibilità';
const FOGLIO_PRENOTAZIONI = 'Prenotazioni';
const NOME_ATTIVITA = 'Le unghie di Laura';
const FOGLIO_TESSERE = 'Tessere';
const FOGLIO_IMPOSTAZIONI = 'Impostazioni tessera';
const SITO = 'https://leunghiedilaura.netlify.app';

/** Da eseguire una volta sola: prepara i due fogli con le intestazioni giuste. */
function setup() {
  const ss = SpreadsheetApp.getActive();

  const orari = ss.getSheetByName(FOGLIO_ORARI) || ss.insertSheet(FOGLIO_ORARI);
  if (orari.getLastRow() === 0) {
    orari.appendRow(['Giorno', 'Ora', 'Stato']);
    orari.getRange('A1:C1').setFontWeight('bold');
    orari.setFrozenRows(1);
    orari.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
    orari.getRange('B2:B').setNumberFormat('@');   // l'ora resta testo: 9:30, 15:00
    const stati = SpreadsheetApp.newDataValidation()
      .requireValueInList(['libero', 'prenotato'], true).build();
    orari.getRange('C2:C').setDataValidation(stati);
    orari.setColumnWidths(1, 3, 130);
  }

  const pren = ss.getSheetByName(FOGLIO_PRENOTAZIONI) || ss.insertSheet(FOGLIO_PRENOTAZIONI);
  if (pren.getLastRow() === 0) {
    pren.appendRow(['Ricevuta il', 'Giorno e ora', 'Nome', 'Servizio', 'Telefono', 'Email', 'Orario dal calendario']);
    pren.getRange('A1:G1').setFontWeight('bold');
    pren.setFrozenRows(1);
  }

  setupTessere();

  const vuoto = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (vuoto && vuoto.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(vuoto);
}

/** Il sito chiede gli orari liberi (oppure, con ?tessera=CODICE, i timbri di una tessera). */
function doGet(e) {
  if (e && e.parameter && e.parameter.tessera) return json(leggiTessera(e.parameter.tessera));
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(FOGLIO_ORARI);
  if (!sh) return json({ ok: false, reason: 'foglio_mancante' });

  const now = new Date();
  const righe = sh.getDataRange().getValues().slice(1);
  const slots = [];
  righe.forEach(function (r) {
    const quando = leggiData(r[0], r[1], tz);
    if (!quando || quando < now) return;
    if (String(r[2]).trim().toLowerCase() === 'prenotato') return;
    slots.push(slotDa(quando, tz));
  });
  slots.sort(function (a, b) { return a.id < b.id ? -1 : 1; });
  return json({ ok: true, slots: slots });
}

/** Il sito invia una richiesta di prenotazione. */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, reason: 'formato' }); }
  if (d.sito) return json({ ok: true });                    // campo trappola per i bot
  if (d.action === 'tessera_nuova') return json(nuovaTessera(d));
  if (d.action === 'tessera_notifiche') return json(salvaNotifiche(d));
  if (d.action !== 'book') return json({ ok: false, reason: 'azione' });

  const nome = pulisci(d.nome, 80), servizio = pulisci(d.servizio, 80);
  const telefono = pulisci(d.telefono, 30), email = pulisci(d.email, 120);
  const quandoTesto = pulisci(d.quando, 120), slotId = pulisci(d.slotId, 20);
  if (!nome || !servizio || !/^[+\d][\d\s./-]{5,}$/.test(telefono) || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return json({ ok: false, reason: 'dati' });
  }
  if (slotId && !/^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}$/.test(slotId)) return json({ ok: false, reason: 'orario' });

  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let etichetta = quandoTesto;
  try {
    if (slotId) {
      const sh = ss.getSheetByName(FOGLIO_ORARI);
      const righe = sh.getDataRange().getValues();
      let trovata = -1;
      for (let i = 1; i < righe.length; i++) {
        const q = leggiData(righe[i][0], righe[i][1], tz);
        if (q && slotDa(q, tz).id === slotId) { trovata = i; etichetta = Utilities.formatDate(q, tz, "EEEE d MMMM 'alle' HH:mm"); break; }
      }
      if (trovata < 0) return json({ ok: false, reason: 'occupato' });
      if (String(righe[trovata][2]).trim().toLowerCase() === 'prenotato') return json({ ok: false, reason: 'occupato' });
      sh.getRange(trovata + 1, 3).setValue('prenotato');
    }
    ss.getSheetByName(FOGLIO_PRENOTAZIONI)
      .appendRow([new Date(), quandoTesto || etichetta, nome, servizio, "'" + telefono, email, slotId ? 'sì' : 'no']);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const laura = Session.getEffectiveUser().getEmail();
  const quando = quandoTesto || etichetta;
  try {
    MailApp.sendEmail({
      to: laura,
      subject: 'Nuova richiesta: ' + servizio + ' – ' + quando,
      replyTo: email,
      body: 'Nuova richiesta dal sito\n\nNome: ' + nome + '\nServizio: ' + servizio + '\nQuando: ' + quando +
            '\nTelefono: ' + telefono + '\nEmail: ' + email +
            (slotId ? '\n\nL\'orario è già stato segnato come prenotato nel foglio.' : '\n\nLa cliente non ha scelto un orario dal calendario: proponile tu l\'orario.')
    });
    MailApp.sendEmail({
      to: email,
      name: NOME_ATTIVITA,
      replyTo: laura,
      subject: NOME_ATTIVITA + ' – ho ricevuto la tua richiesta',
      body: 'Ciao ' + nome + ',\n\ngrazie! Ho ricevuto la tua richiesta:\n\nServizio: ' + servizio + '\nQuando: ' + quando +
            '\n\n' + (slotId ? 'L\'orario è riservato per te: ti scrivo a breve per confermare.' : 'Ti scrivo a breve per proporti l\'orario.') +
            '\nPer cambiare qualcosa rispondi pure a questa email.\n\nA presto,\nLaura'
    });
  } catch (err) {
    // la prenotazione è comunque salvata nel foglio
  }
  return json({ ok: true });
}

/* ---------- tessera fedeltà ---------- */
/*
 * Scheda "Tessere": una riga per cliente. Laura aggiunge i timbri cambiando il numero
 * nella colonna "Timbri" (quando consegna il premio lo rimette a 0).
 * Scheda "Impostazioni tessera": quanti timbri servono e qual è il premio.
 * Il sito riceve solo nome di battesimo, timbri e premio: mai telefono o altri dati.
 */

function setupTessere() {
  const ss = SpreadsheetApp.getActive();
  const t = ss.getSheetByName(FOGLIO_TESSERE) || ss.insertSheet(FOGLIO_TESSERE);
  if (t.getLastRow() === 0) {
    t.appendRow(['Codice', 'Nome', 'Telefono', 'Timbri', 'Premi ricevuti', 'Avvisi e promo', 'Creata il', 'Notifiche (non toccare)']);
    t.getRange('A1:H1').setFontWeight('bold');
    t.setFrozenRows(1);
    t.getRange('C2:C').setNumberFormat('@');
    t.setColumnWidths(1, 7, 120);
  }
  const imp = ss.getSheetByName(FOGLIO_IMPOSTAZIONI) || ss.insertSheet(FOGLIO_IMPOSTAZIONI);
  if (imp.getLastRow() === 0) {
    imp.getRange('A1:B3').setValues([
      ['Timbri per il premio', 10],
      ['Premio', 'da definire con Laura'],
      ['Tessera attiva (sì/no)', 'sì']
    ]);
    imp.getRange('A1:A3').setFontWeight('bold');
    imp.setColumnWidth(1, 200); imp.setColumnWidth(2, 320);
  }
}

/** Menu nel foglio, per mandare un avviso a chi ha attivato le notifiche. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💅 Tessera')
    .addItem('Manda un avviso (promo)…', 'menuAvviso')
    .addItem('Avvisa: ci sono nuove date libere', 'menuNuoveDate')
    .addSeparator()
    .addItem('Prepara le schede della tessera', 'setupTessere')
    .addItem('Imposta il codice segreto delle notifiche…', 'menuSegreto')
    .addToUi();
}

function impostazioniTessera() {
  const sh = SpreadsheetApp.getActive().getSheetByName(FOGLIO_IMPOSTAZIONI);
  const v = sh ? sh.getRange('B1:B3').getValues() : [[10], [''], ['sì']];
  return {
    totale: Math.max(1, Math.min(20, Number(v[0][0]) || 10)),
    premio: String(v[1][0] || '').trim(),
    attiva: String(v[2][0] || 'sì').trim().toLowerCase() !== 'no'
  };
}

function trovaTessera(codice) {
  codice = String(codice || '').trim().toUpperCase();
  if (!/^[A-Z0-9]{8}$/.test(codice)) return null;
  const sh = SpreadsheetApp.getActive().getSheetByName(FOGLIO_TESSERE);
  if (!sh) return null;
  const righe = sh.getDataRange().getValues();
  for (let i = 1; i < righe.length; i++) {
    if (String(righe[i][0]).trim().toUpperCase() === codice) return { sh: sh, riga: i + 1, dati: righe[i] };
  }
  return null;
}

function leggiTessera(codice) {
  const imp = impostazioniTessera();
  const t = trovaTessera(codice);
  if (!t) return { ok: false, reason: 'tessera' };
  return {
    ok: true,
    nome: String(t.dati[1]).trim().split(/\s+/)[0],
    timbri: Math.max(0, Number(t.dati[3]) || 0),
    totale: imp.totale,
    premio: imp.premio,
    attiva: imp.attiva,
    notifiche: !!String(t.dati[7] || '').trim()
  };
}

function nuovaTessera(d) {
  const nome = pulisci(d.nome, 60), telefono = pulisci(d.telefono, 30);
  if (!nome || !/^[+\d][\d\s./-]{5,}$/.test(telefono) || d.privacy !== true) return { ok: false, reason: 'dati' };
  if (!impostazioniTessera().attiva) return { ok: false, reason: 'chiusa' };
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(FOGLIO_TESSERE)) setupTessere();
  const sh = ss.getSheetByName(FOGLIO_TESSERE);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const usati = {};
    sh.getDataRange().getValues().slice(1).forEach(function (r) { usati[String(r[0]).toUpperCase()] = true; });
    let codice;
    do { codice = generaCodice(); } while (usati[codice]);
    sh.appendRow([codice, nome, "'" + telefono, 0, 0, d.promo === true ? 'sì' : 'no', new Date(), '']);
    SpreadsheetApp.flush();
    return { ok: true, codice: codice };
  } finally {
    lock.releaseLock();
  }
}

function generaCodice() {
  const lettere = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';   // senza 0/O e 1/I, che si confondono
  let c = '';
  for (let i = 0; i < 8; i++) c += lettere.charAt(Math.floor(Math.random() * lettere.length));
  return c;
}

/** La cliente attiva (o toglie) le notifiche sul suo telefono. */
function salvaNotifiche(d) {
  const t = trovaTessera(d.codice);
  if (!t) return { ok: false, reason: 'tessera' };
  let iscrizione = '';
  if (d.iscrizione) {
    const s = d.iscrizione;
    if (!s || typeof s.endpoint !== 'string' || !/^https:\/\//.test(s.endpoint) || !s.keys || !s.keys.p256dh || !s.keys.auth) {
      return { ok: false, reason: 'dati' };
    }
    iscrizione = JSON.stringify({ endpoint: s.endpoint.slice(0, 1000), keys: { p256dh: String(s.keys.p256dh).slice(0, 200), auth: String(s.keys.auth).slice(0, 100) } });
  }
  t.sh.getRange(t.riga, 8).setValue(iscrizione);
  if (iscrizione && d.promo === true) t.sh.getRange(t.riga, 6).setValue('sì');
  return { ok: true };
}

function menuAvviso() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Manda un avviso', 'Scrivi il messaggio (per esempio: "Questa settimana nail art a metà prezzo!"). Arriva a chi ha attivato le notifiche e accettato gli avvisi.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const testo = pulisci(r.getResponseText(), 180);
  if (!testo) return;
  ui.alert(inviaAvviso(NOME_ATTIVITA, testo, SITO + '/tessera.html'));
}

function menuNuoveDate() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Avvisa le clienti', 'Mando a tutte quelle che hanno attivato le notifiche: "Ci sono nuove date libere: prenota il tuo posto!"', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  ui.alert(inviaAvviso(NOME_ATTIVITA, 'Ci sono nuove date libere: prenota il tuo posto! 💅', SITO + '/#disponibilita'));
}

function menuSegreto() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Codice segreto delle notifiche', 'Incolla il codice segreto che ti ha dato Andrea (lo stesso impostato sul sito).', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('SEGRETO_NOTIFICHE', r.getResponseText().trim());
  ui.alert('Fatto: codice salvato.');
}

/** Manda la notifica a tutte le tessere con notifiche attive e avvisi accettati. */
function inviaAvviso(titolo, testo, link) {
  const segreto = PropertiesService.getScriptProperties().getProperty('SEGRETO_NOTIFICHE');
  if (!segreto) return 'Manca il codice segreto: usa il menu 💅 Tessera → Imposta il codice segreto.';
  const sh = SpreadsheetApp.getActive().getSheetByName(FOGLIO_TESSERE);
  if (!sh) return 'Non ci sono ancora tessere.';
  const righe = sh.getDataRange().getValues();
  const iscrizioni = [];
  for (let i = 1; i < righe.length; i++) {
    const sub = String(righe[i][7] || '').trim();
    if (!sub || String(righe[i][5]).trim().toLowerCase() !== 'sì') continue;
    try { iscrizioni.push({ riga: i + 1, sub: JSON.parse(sub) }); } catch (e) { /* riga rovinata: la salto */ }
  }
  if (!iscrizioni.length) return 'Nessuna cliente ha ancora attivato le notifiche.';
  const risposta = UrlFetchApp.fetch(SITO + '/.netlify/functions/invia-notifiche', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ segreto: segreto, titolo: titolo, testo: testo, link: link, iscrizioni: iscrizioni })
  });
  let esito;
  try { esito = JSON.parse(risposta.getContentText()); } catch (e) { esito = null; }
  if (!esito || !esito.ok) return 'Non sono riuscita a mandare l\'avviso (' + (esito && esito.reason || risposta.getResponseCode()) + '). Riprova più tardi o chiedi ad Andrea.';
  (esito.scadute || []).forEach(function (riga) { sh.getRange(riga, 8).setValue(''); });   // telefoni che non esistono più
  return 'Avviso mandato a ' + esito.inviate + (esito.inviate === 1 ? ' cliente.' : ' clienti.');
}

/* ---------- funzioni di servizio ---------- */

function leggiData(giorno, ora, tz) {
  if (!giorno || ora === '' || ora === null) return null;
  let d;
  if (giorno instanceof Date) d = new Date(giorno.getTime());
  else {
    const m = String(giorno).trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
    if (!m) return null;
    const anno = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    d = new Date(anno, Number(m[2]) - 1, Number(m[1]));
  }
  let h, mi;
  if (ora instanceof Date) { h = Number(Utilities.formatDate(ora, tz, 'H')); mi = Number(Utilities.formatDate(ora, tz, 'm')); }
  else {
    const t = String(ora).trim().replace('.', ':').match(/^(\d{1,2})(?::(\d{2}))?$/);
    if (!t) return null;
    h = Number(t[1]); mi = Number(t[2] || 0);
  }
  if (h > 23 || mi > 59) return null;
  const giornoTesto = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return Utilities.parseDate(giornoTesto + ' ' + h + ':' + mi, tz, 'yyyy-MM-dd H:m');
}

function slotDa(quando, tz) {
  const date = Utilities.formatDate(quando, tz, 'yyyy-MM-dd');
  const time = Utilities.formatDate(quando, tz, 'HH:mm');
  return { id: date + '_' + time.replace(':', '-'), date: date, time: time };
}

function pulisci(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
