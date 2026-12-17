/**
 * API DELLA WEB-APP - da aggiungere al progetto Apps Script insieme a Codice.gs e AggiornaFISG.gs.
 *
 * Pubblicazione (una sola volta, dal proprietario del foglio):
 *   1. menu FISG > "Configura web-app (codici ed email)": imposta codice di accesso, codice amministratore ed email
 *   2. Apps Script > Distribuisci > Nuova distribuzione > tipo "App web"
 *        Esegui come: Me      Chi ha accesso: Chiunque
 *   3. copiare l'URL che termina con /exec in config.js della web-app
 *
 * La web-app gira con i permessi del proprietario: le schede del foglio possono restare bloccate.
 * Tutte le richieste sono POST con un codice di accesso; senza codice valido non esce alcun dato.
 * Dopo ogni modifica al codice: Distribuisci > Gestisci distribuzioni > Modifica > Nuova versione.
 */

var API = {
  PAUSA_CODICE_ERRATO_MS: 1500   // rallenta chi prova codici a caso
};

var FOGLIO_RILEVATORI = 'Rilevatori';
var FOGLIO_STORICO = 'Storico';
var FOGLIO_CHIUSURE = 'Chiusure';
var STORICO_MAX_RIGHE = 5000;

// Chi sta facendo la richiesta (impostato in gestisci_ a ogni chiamata)
var UTENTE_NOME = '';

/* ---------- FOGLI DI SERVIZIO: Rilevatori, Storico, Chiusure ---------- */

function pulisciTesto_(x, max) {
  // Toglie i caratteri iniziali che il foglio interpreterebbe come formula (= + - @)
  return String(x === null || x === undefined ? '' : x).trim().replace(/^[=+\-@\s]+/, '').slice(0, max || 120);
}

// Crea il foglio se manca (e lo blocca come gli altri, se il foglio è già bloccato)
function assicuraFoglio_(ss, nome, intestazione) {
  var sh = ss.getSheetByName(nome);
  if (sh) return sh;
  sh = ss.insertSheet(nome);
  sh.getRange(1, 1, 1, intestazione.length).setValues([intestazione]);
  try { sh.getRange(1, 1, 1, intestazione.length).setFontWeight('bold'); sh.setFrozenRows(1); } catch (e) { /* solo estetica */ }
  try {
    var reg = ss.getSheetByName(FOGLIO.REGISTRO);
    if (reg && reg.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
      var p = sh.protect().setDescription('Foglio bloccato: modificabile solo dal proprietario');
      p.removeEditors(p.getEditors());
      if (p.canDomainEdit()) p.setDomainEdit(false);
    }
  } catch (e) { /* senza protezione il foglio resta comunque usabile */ }
  return sh;
}

function assicuraFogliServizio_(ss) {
  assicuraFoglio_(ss, FOGLIO_RILEVATORI, ['Nome', 'Codice', 'Attivo (SI/NO)']);
  assicuraFoglio_(ss, FOGLIO_STORICO, ['Data e ora', 'Utente', 'Azione', 'Gara', 'Dettaglio']);
  assicuraFoglio_(ss, FOGLIO_CHIUSURE, ['Gara', 'Chiusa il', 'Chiusa da', 'Registrazioni inviate']);
}

// Cerca un codice personale nel foglio Rilevatori (attivo = tutto tranne "NO"; codice di almeno 6 caratteri)
function rilevatorePerCodice_(ss, codice) {
  if (typeof codice !== 'string' || codice.length < 6) return null;
  var trovato = null;
  righe_(ss, FOGLIO_RILEVATORI).forEach(function (r) {
    var nome = String(r[0] || '').trim();
    if (nome && String(r[1] === null || r[1] === undefined ? '' : r[1]).trim() === codice &&
        String(r[2] || '').trim().toUpperCase() !== 'NO') trovato = nome;
  });
  return trovato;
}

function nomeUtente_(req) {
  return UTENTE_NOME || pulisciTesto_(req && req.rilevatore, 60) || 'codice condiviso';
}

function registraStorico_(ss, req, azione, gara, dettaglio) {
  try {
    var sh = assicuraFoglio_(ss, FOGLIO_STORICO, ['Data e ora', 'Utente', 'Azione', 'Gara', 'Dettaglio']);
    sh.appendRow([new Date(), nomeUtente_(req), azione, pulisciTesto_(gara, 200), pulisciTesto_(dettaglio, 300)]);
    if (sh.getLastRow() > STORICO_MAX_RIGHE) sh.deleteRows(2, 500);
  } catch (e) { /* lo storico non deve mai bloccare l'operazione */ }
}

function descriviVoce_(tecnico, disciplina, fascia, atleta, esito) {
  return [tecnico, disciplina, fascia, atleta ? 'atleta ' + atleta : '', esito].filter(String).join(' - ');
}

// Gara chiusa? Restituisce la riga di "Chiusure" oppure null
function garaChiusa_(ss, gara) {
  var trovata = null;
  righe_(ss, FOGLIO_CHIUSURE).forEach(function (r) { if (gara && String(r[0]) === gara) trovata = r; });
  return trovata;
}

function dataOraChiusura_(riga) {
  if (!riga) return '';
  return riga[1] instanceof Date ? Utilities.formatDate(riga[1], 'Europe/Rome', 'dd/MM/yyyy HH:mm') : String(riga[1] || 'chiusa');
}

var ERRORE_CHIUSA = 'La gara è chiusa: il registro è in sola lettura.';

/* ---------- CONFIGURAZIONE (menu del foglio) ---------- */

function configuraWebApp() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  if (!eProprietario_(ss)) { ui.alert('Solo il proprietario del foglio può configurare la web-app.'); return; }
  var props = PropertiesService.getScriptProperties();

  var chiedi = function (chiave, titolo, testo, minimo) {
    var attuale = props.getProperty(chiave) ? ' (già impostato: lascia vuoto per non cambiarlo)' : '';
    var r = ui.prompt(titolo, testo + attuale, ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return false;
    var valore = r.getResponseText().trim();
    if (!valore) return true;
    if (valore.length < minimo) { ui.alert('Troppo corto: servono almeno ' + minimo + ' caratteri.'); return false; }
    props.setProperty(chiave, valore);
    return true;
  };

  if (!chiedi('CODICE_ACCESSO', 'Codice di accesso', 'Codice che i rilevatori inseriscono nella web-app (min. 6 caratteri):', 6)) return;
  if (!chiedi('CODICE_ADMIN', 'Codice amministratore', 'Codice per aggiornare i dati FISG dalla web-app, diverso dal precedente (min. 8 caratteri):', 8)) return;
  if (!chiedi('EMAIL_REGISTRO', 'Email del registro', 'Indirizzo che riceve la mail con i tecnici registrati:', 5)) return;
  ui.alert('Configurazione salvata. Ricorda: dopo ogni modifica al codice serve una nuova versione della distribuzione.');
}

/* ---------- ENTRY POINT ---------- */

function doGet() {
  return risposta_({ ok: true, servizio: 'Controllo tecnici FISG' });
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    out = gestisci_(req);
  } catch (err) {
    out = { ok: false, errore: 'Richiesta non valida: ' + err.message };
  }
  return risposta_(out);
}

function risposta_(oggetto) {
  return ContentService.createTextOutput(JSON.stringify(oggetto)).setMimeType(ContentService.MimeType.JSON);
}

function codiceCorretto_(dato, chiave) {
  var atteso = PropertiesService.getScriptProperties().getProperty(chiave);
  return !!atteso && typeof dato === 'string' && dato === atteso;
}

/* ---------- AZIONI ---------- */

function gestisci_(req) {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CODICE_ACCESSO')) return { ok: false, errore: 'Web-app non ancora configurata.' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  UTENTE_NOME = '';
  if (!codiceCorretto_(req.codice, 'CODICE_ACCESSO')) {
    // non è il codice condiviso: vale se è il codice personale di un rilevatore attivo
    var nome = rilevatorePerCodice_(ss, req.codice);
    if (!nome) {
      Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
      return { ok: false, accessoNegato: true, errore: 'Codice di accesso non valido.' };
    }
    UTENTE_NOME = nome.slice(0, 60);
  }

  switch (req.azione) {
    case 'accesso':   assicuraFogliServizio_(ss); return { ok: true, utente: UTENTE_NOME, dati: datiIniziali_(ss) };
    case 'controlla': return { ok: true, risultato: valutaRichiesta_(ss, parametri_(ss, req)) };
    case 'registra':  return registraWeb_(ss, req);
    case 'registro':  return { ok: true, righe: registroGara_(ss, String(req.gara || '')), chiusa: dataOraChiusura_(garaChiusa_(ss, String(req.gara || ''))) };
    case 'elimina':   return eliminaWeb_(ss, req);
    case 'modifica':  return modificaWeb_(ss, req);
    case 'reset':     return resetWeb_(ss, req);
    case 'mail':      return mailWeb_(ss, req);
    case 'chiudi':    return chiudiWeb_(ss, req);
    case 'storico':   return storicoWeb_(ss, req);
    case 'aggiorna':  return aggiornaWeb_(req);
    default:          return { ok: false, errore: 'Azione sconosciuta.' };
  }
}

function dataIso_(d) {
  return d instanceof Date ? Utilities.formatDate(d, 'Europe/Rome', 'yyyy-MM-dd') : '';
}

function datiIniziali_(ss) {
  var chiuse = {};
  righe_(ss, FOGLIO_CHIUSURE).forEach(function (r) { chiuse[String(r[0])] = true; });
  var gare = righe_(ss, FOGLIO.GARE).filter(function (r) { return r[0]; }).map(function (r) {
    return { nome: String(r[0]), data: dataIso_(r[1]), dataFine: dataIso_(r[5]), tipo: String(r[2] || ''), id: String(r[3] || ''), luogo: String(r[4] || ''), chiusa: !!chiuse[String(r[0])] };
  });
  var tecnici = righe_(ss, FOGLIO.TECNICI).map(function (r) { return (String(r[0]) + ' ' + String(r[1])).trim(); })
    .filter(String).sort();
  return {
    gare: gare, tecnici: tecnici,
    discipline: DISCIPLINE, fasce: FASCE, categorie: CATEGORIE, tipiSenzaFascia: TIPI_SENZA_FASCIA,
    aggiornamento: statoAggiornamento_(ss)
  };
}

// Controlla e normalizza i campi ricevuti dal browser
function parametri_(ss, req) {
  var testo = pulisciTesto_;
  var scelta = function (x, ammessi) { x = testo(x); return ammessi.indexOf(x) >= 0 ? x : ''; };
  var gara = testo(req.gara, 200);
  if (gara && !righe_(ss, FOGLIO.GARE).some(function (r) { return String(r[0]) === gara; })) gara = '';
  return {
    gara: gara,
    tecnico: testo(req.tecnico),
    disciplina: scelta(req.disciplina, DISCIPLINE),
    fascia: scelta(req.fascia, FASCE),
    categoria: scelta(req.categoria, CATEGORIE),
    atleta: testo(req.atleta),
    nota: testo(req.nota, 200),
    rilevatore: UTENTE_NOME || testo(req.rilevatore, 60),   // con un codice personale il nome è sempre quello del codice
    delega: req.delega === true
  };
}

function registraWeb_(ss, req) {
  var p = parametri_(ss, req);
  if (!p.rilevatore) return { ok: false, errore: 'Indica il nome del rilevatore.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    if (garaChiusa_(ss, p.gara)) return { ok: false, errore: ERRORE_CHIUSA };
    var r = valutaRichiesta_(ss, p);
    if (!r.completo) return { ok: false, errore: 'Compila gara, tecnico, disciplina e fascia.' };
    var esito = inserisciRegistrazione_(ss, p, r);
    if (!esito.registrato) return { ok: true, registrato: false, quando: esito.quando, risultato: r };
    registraStorico_(ss, req, 'Registrazione', p.gara, descriviVoce_(p.tecnico, p.disciplina, p.fascia, p.atleta, ETICHETTE_ESITO[r.esito]));
    return { ok: true, registrato: true, risultato: r, riga: esito.riga, chiave: esito.chiave };
  } finally {
    lock.releaseLock();
  }
}

function registroGara_(ss, gara) {
  if (!gara) return [];
  var out = [];
  righe_(ss, FOGLIO.REGISTRO).forEach(function (r, i) {
    if (String(r[2]) !== gara) return;
    out.push({
      riga: i + 2, chiave: chiaveRiga_(r),
      ora: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Rome', 'dd/MM HH:mm') : String(r[0]),
      rilevatore: String(r[1]), tecnico: String(r[4]), disciplina: String(r[5]), fascia: String(r[6]),
      categoria: String(r[7]), atleta: String(r[8]), qualifica: String(r[9]), esito: String(r[10]),
      motivo: String(r[11]), delega: String(r[12] || 'NO'), nota: String(r[13] || '')
    });
  });
  return out;
}

// Elimina definitivamente le voci indicate (riga + chiave), solo se coincidono con quanto c'è nel foglio
function eliminaWeb_(ss, req) {
  var gara = parametri_(ss, req).gara;
  var voci = Array.isArray(req.voci) ? req.voci.slice(0, 200) : [];
  if (!gara || !voci.length) return { ok: false, errore: 'Nessuna voce selezionata.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    if (garaChiusa_(ss, gara)) return { ok: false, errore: ERRORE_CHIUSA };
    var sh = ss.getSheetByName(FOGLIO.REGISTRO);
    var righe = righe_(ss, FOGLIO.REGISTRO);
    var daEliminare = [];
    voci.forEach(function (v) {
      var n = Number(v.riga);
      var r = righe[n - 2];
      if (n >= 2 && r && String(r[2]) === gara && chiaveRiga_(r) === String(v.chiave) && daEliminare.indexOf(n) < 0) daEliminare.push(n);
    });
    daEliminare.sort(function (a, b) { return b - a; }).forEach(function (n) {
      var x = righe[n - 2];
      registraStorico_(ss, req, 'Eliminazione', gara, descriviVoce_(x[4], x[5], x[6], x[8], x[10]));
      sh.deleteRow(n);
    });
    return { ok: true, eliminate: daEliminare.length, saltate: voci.length - daEliminare.length };
  } finally {
    lock.releaseLock();
  }
}

// Modifica una voce del Registro (tecnico, disciplina, fascia, categoria, atleta, delega, nota) e ricalcola l'esito.
// Si modifica solo se riga e chiave coincidono con quanto c'è nel foglio.
function modificaWeb_(ss, req) {
  var p = parametri_(ss, req);
  var n = Number(req.riga);
  if (!p.gara || !(n >= 2)) return { ok: false, errore: 'Voce non valida.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    if (garaChiusa_(ss, p.gara)) return { ok: false, errore: ERRORE_CHIUSA };
    var righe = righe_(ss, FOGLIO.REGISTRO);
    var attuale = righe[n - 2];
    if (!attuale || String(attuale[2]) !== p.gara || chiaveRiga_(attuale) !== String(req.chiave)) {
      return { ok: false, errore: 'La voce è cambiata nel frattempo: aggiorna l\'elenco e riprova.' };
    }
    var r = valutaRichiesta_(ss, p);
    if (!r.completo) return { ok: false, errore: 'Compila tecnico, disciplina e (se serve) fascia.' };

    var nuova = chiaveVoce_(p.gara, p.tecnico, p.disciplina, p.fascia, p.categoria, p.atleta);
    var doppione = righe.some(function (x, i) {
      return i !== n - 2 && chiaveVoce_(x[2], x[4], x[5], x[6], x[7], x[8]) === nuova;
    });
    if (doppione) return { ok: false, errore: 'Esiste già una voce uguale (stesso tecnico, disciplina, fascia, categoria e atleta).' };

    var sh = ss.getSheetByName(FOGLIO.REGISTRO);
    assicuraColonnaNota_(sh);
    // colonne D..N: tipo, tecnico, disciplina, fascia, categoria, atleta, qualifica, esito, motivo, delega, nota
    sh.getRange(n, 4, 1, 11).setValues([[r.tipo, p.tecnico, p.disciplina, p.fascia, p.categoria, p.atleta,
      r.qualifica, ETICHETTE_ESITO[r.esito] || '', r.motivo, p.delega ? 'SI' : 'NO', p.nota]]);
    registraStorico_(ss, req, 'Modifica', p.gara, 'da: ' + descriviVoce_(attuale[4], attuale[5], attuale[6], attuale[8], attuale[10]) +
      ' | a: ' + descriviVoce_(p.tecnico, p.disciplina, p.fascia, p.atleta, ETICHETTE_ESITO[r.esito]));
    return { ok: true, risultato: r, chiave: chiaveRiga_(sh.getRange(n, 1, 1, 14).getValues()[0]) };
  } finally {
    lock.releaseLock();
  }
}

// Azzera il registro della gara selezionata (solo con il codice amministratore)
function resetWeb_(ss, req) {
  if (!codiceCorretto_(req.codiceAdmin, 'CODICE_ADMIN')) {
    Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
    return { ok: false, errore: 'Codice amministratore non valido.' };
  }
  var gara = parametri_(ss, req).gara;
  if (!gara) return { ok: false, errore: 'Seleziona una gara.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    if (garaChiusa_(ss, gara)) return { ok: false, errore: ERRORE_CHIUSA };
    var sh = ss.getSheetByName(FOGLIO.REGISTRO);
    var righe = righe_(ss, FOGLIO.REGISTRO);
    var n = 0;
    for (var i = righe.length - 1; i >= 0; i--) {
      if (String(righe[i][2]) === gara) { sh.deleteRow(i + 2); n++; }
    }
    registraStorico_(ss, req, 'Azzeramento registro', gara, n + ' voci eliminate');
    return { ok: true, eliminate: n };
  } finally {
    lock.releaseLock();
  }
}

var MAIL_MAX_ORA = 15; // limite di mail inviate dalla web-app in un'ora

function mailWeb_(ss, req) {
  var gara = parametri_(ss, req).gara;
  var cache = CacheService.getScriptCache();
  var inviate = Number(cache.get('mailOra') || 0);
  if (inviate >= MAIL_MAX_ORA) return { ok: false, errore: 'Troppe mail inviate nell\'ultima ora, riprova più tardi.' };
  try {
    var r = inviaMailGara_(ss, gara, req.destinatario);
    cache.put('mailOra', String(inviate + 1), 3600);
    registraStorico_(ss, req, 'Invio mail', gara, r.n + ' registrazioni');
    return { ok: true, n: r.n, destinatario: mascheraEmail_(r.destinatario), copia: mascheraEmail_(r.copia) };
  } catch (e) {
    return { ok: false, errore: e.message };
  }
}

function mascheraEmail_(a) { return a ? a.replace(/^(.).*(@.*)$/, '$1***$2') : ''; }

// "Chiudi gara e invia": manda la mail del registro e, se parte, rende il registro di sola lettura (definitivo)
function chiudiWeb_(ss, req) {
  var gara = parametri_(ss, req).gara;
  if (!gara) return { ok: false, errore: 'Seleziona una gara.' };
  var cache = CacheService.getScriptCache();
  var inviate = Number(cache.get('mailOra') || 0);
  if (inviate >= MAIL_MAX_ORA) return { ok: false, errore: 'Troppe mail inviate nell\'ultima ora, riprova più tardi.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    if (garaChiusa_(ss, gara)) return { ok: false, errore: 'La gara è già chiusa.' };
    var r;
    try {
      r = inviaMailGara_(ss, gara, req.destinatario);
    } catch (e) {
      return { ok: false, errore: 'Mail non inviata, la gara resta aperta: ' + e.message };
    }
    cache.put('mailOra', String(inviate + 1), 3600);
    var sh = assicuraFoglio_(ss, FOGLIO_CHIUSURE, ['Gara', 'Chiusa il', 'Chiusa da', 'Registrazioni inviate']);
    sh.appendRow([gara, new Date(), nomeUtente_(req), r.n]);
    registraStorico_(ss, req, 'Chiusura gara', gara, 'Registro inviato (' + r.n + ' registrazioni) e gara chiusa');
    return { ok: true, n: r.n, destinatario: mascheraEmail_(r.destinatario), copia: mascheraEmail_(r.copia),
      chiusa: dataOraChiusura_(garaChiusa_(ss, gara)) };
  } finally {
    lock.releaseLock();
  }
}

// Ultime operazioni (solo con il codice amministratore); con "tutte" non si filtra per gara
function storicoWeb_(ss, req) {
  if (!codiceCorretto_(req.codiceAdmin, 'CODICE_ADMIN')) {
    Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
    return { ok: false, errore: 'Codice amministratore non valido.' };
  }
  var gara = req.tutte === true ? '' : parametri_(ss, req).gara;
  var out = [];
  righe_(ss, FOGLIO_STORICO).forEach(function (r) {
    if (gara && String(r[3]) !== gara) return;
    out.push({
      ora: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Rome', 'dd/MM/yyyy HH:mm') : String(r[0]),
      utente: String(r[1]), azione: String(r[2]), gara: String(r[3]), dettaglio: String(r[4])
    });
  });
  return { ok: true, voci: out.slice(-200).reverse(), totale: out.length };
}

function aggiornaWeb_(req) {
  if (!codiceCorretto_(req.codiceAdmin, 'CODICE_ADMIN')) {
    Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
    return { ok: false, errore: 'Codice amministratore non valido.' };
  }
  var esito = aggiornaDati();
  registraStorico_(SpreadsheetApp.getActiveSpreadsheet(), req, 'Aggiornamento dati FISG', '', '');
  return { ok: true, esito: esito };
}
