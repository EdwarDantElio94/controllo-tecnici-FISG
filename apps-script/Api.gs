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
  if (!codiceCorretto_(req.codice, 'CODICE_ACCESSO')) {
    Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
    return { ok: false, accessoNegato: true, errore: 'Codice di accesso non valido.' };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  switch (req.azione) {
    case 'accesso':   return { ok: true, dati: datiIniziali_(ss) };
    case 'controlla': return { ok: true, risultato: valutaRichiesta_(ss, parametri_(ss, req)) };
    case 'registra':  return registraWeb_(ss, req);
    case 'registro':  return { ok: true, righe: registroGara_(ss, String(req.gara || '')) };
    case 'mail':      return mailWeb_(ss, req);
    case 'aggiorna':  return aggiornaWeb_(req);
    default:          return { ok: false, errore: 'Azione sconosciuta.' };
  }
}

function dataIso_(d) {
  return d instanceof Date ? Utilities.formatDate(d, 'Europe/Rome', 'yyyy-MM-dd') : '';
}

function datiIniziali_(ss) {
  var gare = righe_(ss, FOGLIO.GARE).filter(function (r) { return r[0]; }).map(function (r) {
    return { nome: String(r[0]), data: dataIso_(r[1]), tipo: String(r[2] || ''), id: String(r[3] || ''), luogo: String(r[4] || '') };
  });
  var tecnici = righe_(ss, FOGLIO.TECNICI).map(function (r) { return (String(r[0]) + ' ' + String(r[1])).trim(); })
    .filter(String).sort();
  return {
    gare: gare, tecnici: tecnici,
    discipline: DISCIPLINE, fasce: FASCE, categorie: CATEGORIE, tipiSenzaFascia: TIPI_SENZA_FASCIA,
    ultimoAggiornamento: PropertiesService.getDocumentProperties().getProperty('ultimoAggiornamento') || ''
  };
}

// Controlla e normalizza i campi ricevuti dal browser
function parametri_(ss, req) {
  var testo = function (x, max) { return String(x === null || x === undefined ? '' : x).trim().slice(0, max || 120); };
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
    rilevatore: testo(req.rilevatore, 60),
    delega: req.delega === true
  };
}

function registraWeb_(ss, req) {
  var p = parametri_(ss, req);
  if (!p.rilevatore) return { ok: false, errore: 'Indica il nome del rilevatore.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, errore: 'Sistema occupato, riprova.' };
  try {
    var r = valutaRichiesta_(ss, p);
    if (!r.completo) return { ok: false, errore: 'Compila gara, tecnico, disciplina e fascia.' };
    var esito = inserisciRegistrazione_(ss, p, r);
    if (!esito.registrato) return { ok: true, registrato: false, quando: esito.quando, risultato: r };
    return { ok: true, registrato: true, risultato: r };
  } finally {
    lock.releaseLock();
  }
}

function registroGara_(ss, gara) {
  if (!gara) return [];
  return righe_(ss, FOGLIO.REGISTRO).filter(function (r) { return String(r[2]) === gara; }).map(function (r) {
    return {
      ora: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Rome', 'dd/MM HH:mm') : String(r[0]),
      rilevatore: String(r[1]), tecnico: String(r[4]), disciplina: String(r[5]), fascia: String(r[6]),
      categoria: String(r[7]), atleta: String(r[8]), qualifica: String(r[9]), esito: String(r[10]),
      motivo: String(r[11]), delega: String(r[12] || 'NO')
    };
  });
}

function mailWeb_(ss, req) {
  var gara = parametri_(ss, req).gara;
  try {
    var r = inviaMailGara_(ss, gara);
    return { ok: true, n: r.n, destinatario: r.destinatario.replace(/^(.).*(@.*)$/, '$1***$2') };
  } catch (e) {
    return { ok: false, errore: e.message };
  }
}

function aggiornaWeb_(req) {
  if (!codiceCorretto_(req.codiceAdmin, 'CODICE_ADMIN')) {
    Utilities.sleep(API.PAUSA_CODICE_ERRATO_MS);
    return { ok: false, errore: 'Codice amministratore non valido.' };
  }
  var esito = aggiornaDati();
  return { ok: true, esito: esito, ultimoAggiornamento: PropertiesService.getDocumentProperties().getProperty('ultimoAggiornamento') || '' };
}
