/**
 * AGGIORNAMENTO AUTOMATICO DA FISG - elenco tecnici e calendario gare.
 * File da aggiungere al progetto Apps Script insieme a Codice.gs (usa le sue funzioni).
 *
 * Installazione, una sola volta:
 *   1. esegui "attivaAggiornamentoAutomatico" (autorizza quando richiesto)
 *   2. esegui "aggiornaDati" per la prima prova
 * Da quel momento i dati si aggiornano all'apertura del foglio, al massimo una volta al mese. Menu "FISG" per l'aggiornamento manuale.
 *
 * Schede create/aggiornate: Tecnici, Gare (sostituite a ogni aggiornamento), Import_Tecnici (dati grezzi per controllo).
 */

var FISG = {
  BASE: 'https://www.fisg.it/wp-includes/sportform/ajax/',
  PAGINA_TECNICI: 'https://www.fisg.it/tecnici-udg/?function=t',
  CALENDARI: [{ url: 'https://www.fisg.it/calendario-artistico/', disciplina: '1' }], // per Danza/Sincro aggiungere pagina e codice disciplina
  PAUSA_MS: 400,        // pausa tra le richieste al calendario
  MAX_TIPI: 120,        // pagine gara lette per aggiornamento, per ricavare il tipo
  UA: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
  DISCIPLINE: ['Artistico', 'Danza', 'Sincro'],
  PAGINA: 20,
  STATO: { etichetta: 'A17', testo: 'B17' }
};

/* ---------- MENU E TRIGGER ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('FISG')
    .addItem('Aggiorna dati ora', 'aggiornaDati')
    .addItem('Attiva aggiornamento automatico', 'attivaAggiornamentoAutomatico')
    .addSeparator()
    .addItem('Invia registro gara via mail', 'inviaRegistroMail')
    .addSeparator()
    .addItem('Configura web-app (codici ed email)', 'configuraWebApp')
    .addItem('Blocca foglio (solo proprietario)', 'bloccaFoglio')
    .addItem('Sblocca foglio (solo proprietario)', 'sbloccaFoglio')
    .addToUi();
}

// Trigger installabile: la funzione semplice onOpen non può accedere a siti esterni
function attivaAggiornamentoAutomatico() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'aggiornaAllApertura') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('aggiornaAllApertura').forSpreadsheet(ss).onOpen().create();
  ss.toast('Aggiornamento automatico attivo: parte all\'apertura, al massimo una volta al mese.');
}

// All'apertura aggiorna solo se è passato il tempo previsto (di norma un mese).
// Dal menu FISG > "Aggiorna dati ora" si aggiorna sempre.
function aggiornaAllApertura() {
  var props = PropertiesService.getDocumentProperties();
  var prossimo = Number(props.getProperty('prossimoAggiornamento') || 0);
  if (Date.now() < prossimo) return;
  aggiornaDati();
}

/* ---------- STATO DELL'AGGIORNAMENTO ---------- */

// Data dell'ultimo aggiornamento (salvata) e conteggi letti in questo momento dalle schede Tecnici e Gare
function secondi_(inizio) {
  return Math.round((Date.now() - inizio) / 1000) + ' s';
}

function statoAggiornamento_(ss) {
  var dp = PropertiesService.getDocumentProperties();
  var quando = String(dp.getProperty('ultimoAggiornamento') || '').split(' - ')[0]; // compatibile con il vecchio formato
  var gare = righe_(ss, FOGLIO.GARE).filter(function (r) { return String(r[0] || '').trim(); });
  return {
    quando: quando,
    esito: String(dp.getProperty('esitoAggiornamento') || ''),
    tecnici: righe_(ss, FOGLIO.TECNICI).filter(function (r) { return String(r[0] || '').trim(); }).length,
    gare: gare.length,
    senzaTipo: gare.filter(function (r) { return !String(r[2] || '').trim(); }).length
  };
}

// Scrive nella scheda Controllo (A17/B17): data e ora dell'aggiornamento, numero di tecnici e di gare
function scriviStatoNelFoglio_(ss, sh) {
  sh = sh || ss.getSheetByName(FOGLIO.CONTROLLO);
  if (!sh) return;
  var st = statoAggiornamento_(ss);
  var testo = (st.quando || 'data non registrata') + ' - Tecnici: ' + st.tecnici + ' | Gare: ' + st.gare +
    (st.senzaTipo ? ' (tipo mancante per ' + st.senzaTipo + ')' : '') +
    (/NON/.test(st.esito) ? ' | ' + st.esito : '');
  sh.getRange(FISG.STATO.etichetta).setValue('Ultimo aggiornamento').setFontWeight('bold');
  sh.getRange(FISG.STATO.testo).setValue(testo).setWrap(true);
}

/* ---------- AGGIORNAMENTO ---------- */

function aggiornaDati() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!eProprietario_(ss)) {
    ss.toast('L\'aggiornamento dei dati può essere lanciato solo dal proprietario del foglio.');
    return 'Solo il proprietario può aggiornare i dati';
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return 'Aggiornamento già in corso'; // un altro aggiornamento è già in corso

  var esiti = [];
  variazioniUltime_ = { Tecnici: [], Gare: [] };
  try {
    try {
      var t0 = Date.now();
      esiti.push('Tecnici: ' + aggiornaTecnici_(ss) + ' righe (' + secondi_(t0) + ')');
    } catch (e) {
      esiti.push('Tecnici NON aggiornati (' + e.message + ')');
    }
    try {
      var t1 = Date.now();
      esiti.push('Gare: ' + aggiornaGare_(ss) + ' righe (' + secondi_(t1) + ')');
    } catch (e) {
      esiti.push('Gare NON aggiornate (' + e.message + ')');
    }
    aggiornaElencoTecnici_(ss);
  } finally {
    lock.releaseLock();
  }

  // Prossimo aggiornamento automatico: 30 giorni se tutto ok; 1 giorno se mancano tipi di gara; 1 ora se c'è stato un errore
  var testoEsiti = esiti.join(' | ');
  var attesaOre = /NON/.test(testoEsiti) ? 1 : (/da leggere al prossimo/.test(testoEsiti) ? 24 : 24 * 30);
  PropertiesService.getDocumentProperties().setProperty('prossimoAggiornamento', String(Date.now() + attesaOre * 3600 * 1000));

  var quando = Utilities.formatDate(new Date(), 'Europe/Rome', 'dd/MM/yyyy HH:mm');
  var dp = PropertiesService.getDocumentProperties();
  dp.setProperty('ultimoAggiornamento', quando);
  dp.setProperty('esitoAggiornamento', testoEsiti);
  scriviStatoNelFoglio_(ss);
  try { mailAggiornamento_(ss, testoEsiti, quando, attesaOre); } catch (e) { /* la mail non deve mai bloccare l'aggiornamento */ }
  try { ss.toast(testoEsiti, 'Aggiornamento FISG', 8); } catch (e) { /* chiamato dalla web-app: nessuna interfaccia */ }
  return testoEsiti;
}

/* ---------- TECNICI ---------- */

function aggiornaTecnici_(ss) {
  var pagina = scarica_(FISG.PAGINA_TECNICI);
  var stagioneId = idStagione_(pagina, 'season_id');
  var discipline = opzioni_(pagina, 'discipline_id');
  var params = estraiParametri_(pagina, 'findTecUdgContent_ajax.php');
  if (!params.length) throw new Error('parametri della richiesta non trovati');

  var persone = {};   // nome normalizzato -> record
  var grezzo = [['Disciplina', 'Colonne...']];

  function elabora(righe, nomeDisc, etichetta) {
    if (!righe.length) return;
    var intest = trovaIntestazione_(righe);
    var corpo = righe.slice(intest.indice >= 0 ? intest.indice + 1 : 0);
    corpo.forEach(function (celle) {
      grezzo.push([etichetta].concat(celle));
      var nome = nomeDa_(celle, intest);
      var livello = livelloDa_(celle, intest);
      if (!nome || livello === '') return;
      var disc = nomeDisc;
      if (!disc) {
        // Senza filtro: la disciplina si legge dalla riga; i MdB senza disciplina valgono per tutte
        disc = FISG.DISCIPLINE.filter(function (d) {
          return celle.some(function (c) { return normalizza_(c) === normalizza_(d); });
        })[0];
        if (!disc) {
          if (livello !== 'MdB' && livello !== ASPIRANTE) return;
          disc = 'Artistico';
        }
      }
      var chiave = normalizza_(nome);
      var p = persone[chiave] || (persone[chiave] = { nome: nome, Artistico: '', Danza: '', Sincro: '' });
      if (migliore_(livello, p[disc])) p[disc] = livello;
    });
  }

  FISG.DISCIPLINE.forEach(function (nomeDisc) {
    var opt = discipline.filter(function (o) { return normalizza_(o.testo) === normalizza_(nomeDisc); })[0];
    if (!opt) return;
    var payload = riempi_(params, { season_id: stagioneId, discipline_id: opt.valore });
    elabora(righeTabella_(chiama_(FISG.BASE + 'findTecUdgContent_ajax.php', payload, FISG.PAGINA_TECNICI)), nomeDisc, nomeDisc);
  });

  // Secondo passaggio SENZA filtro disciplina: i Maestri di Base spesso non hanno una disciplina
  // associata e con il filtro "Artistico" non compaiono.
  Utilities.sleep(FISG.PAUSA_MS);
  var senzaFiltro = riempi_(params, { season_id: stagioneId, discipline_id: '' });
  elabora(righeTabella_(chiama_(FISG.BASE + 'findTecUdgContent_ajax.php', senzaFiltro, FISG.PAGINA_TECNICI)), '', 'Tutte');

  var elenco = Object.keys(persone).map(function (k) { return persone[k]; });
  if (!elenco.length) throw new Error('nessun tecnico letto, elenco precedente mantenuto');

  elenco.sort(function (a, b) { return a.nome < b.nome ? -1 : 1; });
  var sh = ss.getSheetByName(FOGLIO.TECNICI) || ss.insertSheet(FOGLIO.TECNICI);
  var prima = istantaneaTecnici_(sh);   // per la traccia delle variazioni
  if (sh.getLastRow() < 1) {
    sh.getRange(1, 1, 1, 6).setValues([['Cognome', 'Nome', 'Artistico', 'Danza', 'Sincro', 'In regola (SI/NO)']]).setFontWeight('bold');
  }
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(6, sh.getLastColumn())).clearContent();
  var valori = elenco.map(function (p) { return [p.nome, '', p.Artistico, p.Danza, p.Sincro, 'SI']; });
  var area = sh.getRange(2, 1, valori.length, 6);
  area.setNumberFormat('@');
  area.setValues(valori);

  try { registraVariazioni_(ss, 'Tecnici', variazioniTecnici_(prima, elenco)); } catch (e) { /* la traccia non deve mai bloccare l'aggiornamento */ }
  scriviGrezzo_(ss, 'Import_Tecnici', grezzo);
  return valori.length;
}

function trovaIntestazione_(righe) {
  var res = { indice: -1, nome: -1, cognome: -1, qualifica: -1 };
  for (var i = 0; i < Math.min(righe.length, 5); i++) {
    var n = righe[i].map(normalizza_);
    var q = n.findIndex(function (c) { return /qualifica|livello|ruolo/.test(c); });
    var nn = n.findIndex(function (c) { return /^nome$|nominativo|cognome e nome|nome e cognome|tecnico/.test(c); });
    var cc = n.findIndex(function (c) { return /^cognome$/.test(c); });
    if (q >= 0 || nn >= 0 || cc >= 0) {
      res = { indice: i, nome: nn, cognome: cc, qualifica: q };
      break;
    }
  }
  return res;
}

function nomeDa_(celle, intest) {
  if (intest.cognome >= 0 && intest.nome >= 0 && intest.cognome !== intest.nome) {
    return (celle[intest.cognome] + ' ' + celle[intest.nome]).replace(/\s+/g, ' ').trim();
  }
  if (intest.nome >= 0) return String(celle[intest.nome] || '').trim();
  if (intest.cognome >= 0) return String(celle[intest.cognome] || '').trim();
  // Senza intestazione: prima cella con lettere e non numerica (quindi non il numero di tessera)
  for (var i = 0; i < celle.length; i++) {
    if (/[A-Za-zÀ-ÿ]{2,}/.test(celle[i]) && !/livello|maestro|istruttore/i.test(celle[i])) return celle[i].trim();
  }
  return '';
}

function livelloDa_(celle, intest) {
  if (intest.qualifica >= 0) {
    var l = livelloDaTesto_(celle[intest.qualifica]);
    if (l !== '') return l;
  }
  for (var i = 0; i < celle.length; i++) {
    var v = livelloDaTesto_(celle[i]);
    if (v !== '') return v;
  }
  return '';
}

function livelloDaTesto_(testo) {
  var s = normalizza_(testo || '');
  var romani = { i: '1', ii: '2', iii: '3', iv: '4' };
  var m = s.match(/\b([1-4])\s*[°ºo]?\s*(?:livello|liv)\b|\blivello\s*([1-4])\b|\b([1-4])\s*°/);
  if (m) return m[1] || m[2] || m[3];
  m = s.match(/\b(iv|iii|ii|i)\s*[°ºo]?\s*(?:livello|liv)\b/);
  if (m) return romani[m[1]];
  // L'aspirante non ha ancora la qualifica: resta "Aspirante Maestro di base" (nessun livello)
  if (/aspirante/.test(s)) return ASPIRANTE;
  if (/maestro di base|istruttore|\bmdb\b/.test(s)) return 'MdB';
  return '';
}

function migliore_(nuovo, attuale) {
  if (attuale === '' || attuale === undefined) return true;
  return grado_(nuovo) > grado_(attuale);
}

/* ---------- GARE ---------- */

function aggiornaGare_(ss) {
  var gare = [];

  FISG.CALENDARI.forEach(function (cal) {
    var sessione = sessioneCalendario_(cal.url);
    var anno = stagioneAnno_();
    var da = formatoData_(new Date(anno, 6, 1), true);
    var a = formatoData_(new Date(anno + 1, 5, 30), true);

    // Come fa il sito: richieste da 20 eventi, con posizione di partenza crescente
    var offset = 0, viste = {};
    for (var giro = 0; giro < 100; giro++) {
      if (giro > 0) Utilities.sleep(FISG.PAUSA_MS);
      var boxes = richiediGare_(cal, sessione, da, a, offset);
      var nuove = 0;
      boxes.forEach(function (b) {
        var g = parsaBox_(b);
        if (g.id && !viste[g.id]) { viste[g.id] = true; gare.push(g); nuove++; }
      });
      if (boxes.length < FISG.PAGINA || nuove === 0) break;
      offset += FISG.PAGINA;
    }
  });

  if (!gare.length) throw new Error('nessuna gara ricevuta [' + ultimo_.risposta + ']');

  gare.sort(function (x, y) {
    return (x.data ? x.data.getTime() : 0) - (y.data ? y.data.getTime() : 0);
  });

  var sh = ss.getSheetByName(FOGLIO.GARE) || ss.insertSheet(FOGLIO.GARE);

  // Il tipo di gara non è nell'elenco: lo ricordo da un aggiornamento all'altro (anche se corretto a mano)
  var noti = {};
  var gareVecchie = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues() : [];
  gareVecchie.forEach(function (r) {
    if (r[3] && r[2]) noti[String(r[3])] = String(r[2]);
  });
  gare.forEach(function (g) { g.tipo = noti[g.id] || ''; });
  var tipi = completaTipi_(gare);

  // Nomi unici: serve perché la scheda Controllo identifica la gara dal nome
  var conteggio = {};
  gare.forEach(function (g) { conteggio[g.nome] = (conteggio[g.nome] || 0) + 1; });
  var valori = gare.map(function (g) {
    var etichetta = g.nome;
    if (conteggio[g.nome] > 1 && g.data) etichetta += ' (' + formatoData_(g.data, false) + ')';
    return [etichetta, g.data || '', g.tipo, g.id, g.luogo, g.dataFine || '', g.dateTesto || ''];
  });

  sh.getRange(1, 1, 1, 7).setValues([['Nome gara', 'Data', 'Tipo', 'Id FISG', 'Luogo', 'Data fine', 'Date (testo FISG)']]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(7, sh.getLastColumn())).clearContent();
  sh.getRange(2, 1, valori.length, 7).setValues(valori);
  sh.getRange(2, 2, valori.length, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(2, 6, valori.length, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(2, 3, valori.length, 1).setDataValidation(lista_(TIPI_GARA, true));
  sh.setFrozenRows(1);

  try { registraVariazioni_(ss, 'Gare', variazioniGare_(gareVecchie, valori)); } catch (e) { /* la traccia non deve mai bloccare l'aggiornamento */ }

  var senzaTipo = gare.filter(function (g) { return !g.tipo; }).length;
  var dettaglio = [];
  if (senzaTipo) dettaglio.push('tipo non noto per ' + senzaTipo);
  if (tipi.rimanenti) dettaglio.push(tipi.rimanenti + ' da leggere al prossimo aggiornamento');
  if (tipi.pagine) dettaglio.push('pagine gara lette: ' + tipi.pagine);
  return valori.length + (dettaglio.length ? ' (' + dettaglio.join(', ') + ')' : '');
}

function formatoData_(d, iso) {
  var g = ('0' + d.getDate()).slice(-2), m = ('0' + (d.getMonth() + 1)).slice(-2);
  return iso ? d.getFullYear() + '-' + m + '-' + g : g + '/' + m + '/' + d.getFullYear();
}

var ultimo_ = { risposta: '' }; // serve solo per spiegare gli errori

/* La pagina del calendario fornisce un cookie di sessione (e, se presente, un token ihsrc) da rimandare nelle richieste */
function sessioneCalendario_(urlPagina) {
  var r = UrlFetchApp.fetch(urlPagina, {
    muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': FISG.UA, 'Accept': 'text/html,application/xhtml+xml', 'Accept-Language': 'it-IT,it;q=0.9' }
  });
  if (r.getResponseCode() !== 200) throw new Error('pagina calendario HTTP ' + r.getResponseCode());
  return { ihsrc: estraiToken_(r.getContentText()), cookie: estraiCookie_(r) };
}

function estraiToken_(html) {
  var m, i, tag;
  var metas = html.match(/<meta\b[^>]*>/gi) || [];
  for (i = 0; i < metas.length; i++) {
    if (/ihsrc/i.test(metas[i]) && (m = metas[i].match(/content\s*=\s*["']([^"']+)["']/i))) return m[1];
  }
  var inputs = html.match(/<input\b[^>]*>/gi) || [];
  for (i = 0; i < inputs.length; i++) {
    if (/ihsrc/i.test(inputs[i]) && (m = inputs[i].match(/value\s*=\s*["']([^"']+)["']/i))) return m[1];
  }
  m = html.match(/data-ihsrc\s*=\s*["']([^"']+)["']/i) || html.match(/["']?ihsrc["']?\s*[:=]\s*["']([^"']+)["']/i);
  return m ? m[1] : '';
}

function estraiCookie_(risposta) {
  var h = risposta.getAllHeaders();
  var sc = h['Set-Cookie'] || h['set-cookie'];
  if (!sc) return '';
  var voci = Array.isArray(sc) ? sc : [sc];
  return voci.map(function (v) { return String(v).split(';')[0].trim(); })
    .filter(function (v) { return v.indexOf('=') !== -1; }).join('; ');
}

function richiediGare_(cal, sessione, da, a, offset) {
  var colori = ['#9f4f98', '#f08300', '#df95c0', '#f9b2de', '#1e92cf', '#00925b', '#aa1a19', '#df1d1f', '#f2ae00', '#4dc0e3'];
  var payload = { cmd: 'calendarEvents' };
  colori.forEach(function (c, i) { payload['disciplineWP[' + (i + 1) + '][discipline_color]'] = c; });
  payload.wp_site_id = '1';
  payload.discipline_id = cal.disciplina;
  payload.date_from = da;
  payload.date_to = a;
  payload.place = '';
  payload.mid = '';
  payload.limit_from = String(offset);
  payload.limit_to = String(FISG.PAGINA);   // numero di eventi richiesti, non posizione finale
  payload.level_id = '';
  payload.format_id = '0';
  payload.name = '';
  payload.season_id = '0';
  payload.league_level_id = '0';
  payload.group_id = '0';
  payload.calendar_id = '0';
  if (sessione.ihsrc) payload.ihsrc = sessione.ihsrc;

  var headers = {
    'User-Agent': FISG.UA, 'Accept': 'application/json, text/html;q=0.9, */*;q=0.8',
    'Accept-Language': 'it-IT,it;q=0.9', 'Referer': cal.url, 'Origin': 'https://www.fisg.it'
  };
  if (sessione.cookie) headers['Cookie'] = sessione.cookie;

  var r = UrlFetchApp.fetch(FISG.BASE + 'getContent.php', {
    method: 'post', payload: payload, muteHttpExceptions: true, followRedirects: true, headers: headers
  });
  var corpo = r.getContentText();
  ultimo_.risposta = 'HTTP ' + r.getResponseCode() + ' ' + String(corpo).slice(0, 200).replace(/\s+/g, ' ');
  if (r.getResponseCode() !== 200) throw new Error('calendario HTTP ' + r.getResponseCode());
  var dati;
  try { dati = JSON.parse(corpo); } catch (e) { throw new Error('risposta del calendario non JSON'); }
  if (!dati || !Array.isArray(dati.data)) throw new Error('risposta del calendario inattesa: ' + ultimo_.risposta);
  return dati.data;
}

/* Il tipo di gara (Livello) si legge dalla pagina della singola gara; poche pagine per volta */
// Legge dalle pagine delle singole gare il tipo ("Livello"), solo dove serve:
//  - le gare finite da più di una settimana non vengono lette (non servono per i controlli);
//  - se una pagina non contiene il livello, non si riprova per 30 giorni (prima si rileggeva ogni volta);
//  - al massimo MAX_TIPI pagine per aggiornamento, il resto al giro successivo.
// Restituisce { pagine: pagine lette, rimanenti: gare ancora da leggere }.
function completaTipi_(gare) {
  var props = PropertiesService.getDocumentProperties();
  var falliti = {};
  try { falliti = JSON.parse(props.getProperty('tipiNonTrovati') || '{}'); } catch (e) { falliti = {}; }
  var ora = Date.now(), trentaGiorni = 30 * 24 * 3600 * 1000, settimana = 7 * 24 * 3600 * 1000;

  var candidate = gare.filter(function (g) {
    if (g.tipo || !g.id) return false;
    var fine = (g.dataFine || g.data);
    if (fine && ora - fine.getTime() > settimana) return false;           // gara già conclusa
    if (falliti[g.id] && ora - falliti[g.id] < trentaGiorni) return false; // già provata senza successo
    return true;
  });
  var daFare = candidate.slice(0, FISG.MAX_TIPI);

  for (var i = 0; i < daFare.length; i += 20) {
    var gruppo = daFare.slice(i, i + 20);
    var risposte;
    try {
      risposte = UrlFetchApp.fetchAll(gruppo.map(function (g) {
        return { url: 'https://www.fisg.it/competition/?id=' + g.id, muteHttpExceptions: true,
                 followRedirects: true, headers: { 'User-Agent': FISG.UA } };
      }));
    } catch (e) { break; }
    risposte.forEach(function (r, k) {
      if (r.getResponseCode() !== 200) return;
      gruppo[k].tipo = tipoDaPagina_(r.getContentText());
      if (!gruppo[k].tipo) falliti[gruppo[k].id] = ora;
    });
    Utilities.sleep(200);
  }

  Object.keys(falliti).forEach(function (id) { if (ora - falliti[id] > trentaGiorni) delete falliti[id]; });
  props.setProperty('tipiNonTrovati', JSON.stringify(falliti));
  return { pagine: daFare.length, rimanenti: candidate.length - daFare.length };
}

function tipoDaPagina_(html) {
  var t = testo_(html), re = /Livello\s+([^\n]+)/gi, m;
  while ((m = re.exec(t)) !== null) {
    var tipo = tipoDaTesto_('livello ' + m[1]);
    if (tipo) return tipo;
  }
  return '';
}

function parsaBox_(box) {
  var h = typeof box === 'string' ? box : JSON.stringify(box);
  var t = testo_(h);
  var id = (h.match(/competition\/\?id=(\d+)/) || [])[1] || '';

  // Nome: link con classe link-no-decoration; in alternativa un titolo o la prima riga
  var nm = h.match(/<a[^>]*class=["'][^"']*link-no-decoration[^"']*["'][^>]*>([\s\S]*?)<\/a>/i) ||
           h.match(/<h[1-6][^>]*>([\s\S]*?)<\/h[1-6]>/i);
  var nome = nm ? testo_(nm[1]).replace(/\n/g, ' ') : '';
  if (!nome) {
    nome = t.split('\n').filter(function (l) { return l && !/^\d{1,2}\/\d{1,2}\/\d{4}/.test(l); })[0] || '(senza nome)';
  }

  // Date: blocco dopo calendar.svg, altrimenti la prima data nel testo
  var blocco = h.match(/calendar\.svg[\s\S]*?<div[^>]*>([\s\S]*?)<\/div>/i);
  var testoDate = blocco ? testo_(blocco[1]) : t;
  var date = intervalloDate_(testoDate);
  var data = date.inizio, dataFine = date.fine;

  var lm = h.match(/location\.svg[\s\S]*?<div[^>]*>([\s\S]*?)<\/div>/i);
  var luogo = lm ? testo_(lm[1]).replace(/\n/g, ' ') : '';

  return { id: id, nome: nome, data: data, dataFine: dataFine, dateTesto: testoDate.replace(/\s+/g, ' ').trim(), tipo: '', luogo: luogo };
}

// Ricava data di inizio e di fine dal testo delle date di una gara.
// Casi gestiti: "20/12/2026 - 21/12/2026", "20 - 21/12/2026", "20/12/2026" (un solo giorno: la fine coincide con l'inizio).
function intervalloDate_(testo) {
  var t = String(testo || '');
  var crea = function (g, m, a) { return new Date(Number(a), Number(m) - 1, Number(g)); };
  var complete = [], re = /(\d{1,2})\/(\d{1,2})\/(\d{4})/g, m;
  while ((m = re.exec(t)) !== null) complete.push(m);
  if (!complete.length) return { inizio: '', fine: '' };
  if (complete.length >= 2) {
    var ultimo = complete[complete.length - 1];
    return { inizio: crea(complete[0][1], complete[0][2], complete[0][3]), fine: crea(ultimo[1], ultimo[2], ultimo[3]) };
  }
  var unica = complete[0];
  var breve = t.match(/(\d{1,2})\s*[-\u2013\u2014]\s*(\d{1,2})\/(\d{1,2})\/(\d{4})/); // "20 - 21/12/2026"
  if (breve) return { inizio: crea(breve[1], breve[3], breve[4]), fine: crea(breve[2], breve[3], breve[4]) };
  var d = crea(unica[1], unica[2], unica[3]);
  return { inizio: d, fine: d };
}

// Il campo "Livello" ha la precedenza: il "Formato" può dire "Internazionali Interclub" anche per gare nazionali
function tipoDaTesto_(testo) {
  var s = normalizza_(testo);
  var l = s.match(/livello\W+([a-z]+)/);
  var cerca = l ? l[1] : s;
  if (/\binternazionale\b|\binternational\b|\bcontinental\b|\bcontinentale\b/.test(cerca)) return 'Internazionale';
  if (/\binterregionale\b|\binterregional\b/.test(cerca)) return 'Interregionale';
  if (/\bnazionale\b|\bnational\b/.test(cerca)) return 'Nazionale';
  if (/\bregionale\b|\bregional\b|\bprovinciale\b|\bprovincial\b/.test(cerca)) return 'Regionale';
  if (/\bintersociet\w*|\bintersocial\w*/.test(cerca)) return 'Intersociale';
  if (/\bsociale\b|\bsocietaria\b/.test(cerca)) return 'Sociale';
  return '';
}

/* ---------- RICHIESTE E ANALISI HTML ---------- */

function scarica_(url) {
  var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (r.getResponseCode() !== 200) throw new Error('pagina ' + r.getResponseCode());
  return r.getContentText();
}

// Le richieste del sito sono POST che rispondono con JSON {status: 0, data: ...}
function chiama_(url, payload, referer) {
  var r = UrlFetchApp.fetch(url, {
    method: 'post', payload: payload, muteHttpExceptions: true,
    headers: { 'X-Requested-With': 'XMLHttpRequest', 'Referer': referer }
  });
  var corpo = r.getContentText();
  if (r.getResponseCode() !== 200) throw new Error('HTTP ' + r.getResponseCode());
  var j;
  try { j = JSON.parse(corpo); } catch (e) {
    throw new Error('risposta non JSON: ' + corpo.slice(0, 120).replace(/\s+/g, ' '));
  }
  // Alcune richieste rispondono con la busta {status: 0, data: ...}, altre direttamente con il contenuto
  if (j !== null && typeof j === 'object' && !Array.isArray(j) && j.hasOwnProperty('status')) {
    if (j.status !== 0) throw new Error('risposta con errore: ' + corpo.slice(0, 160).replace(/\s+/g, ' '));
    return j.data;
  }
  return j;
}

// Legge dalla pagina i nomi dei parametri che il sito stesso invia (es. "season_id: jQuery("#season_id").val()")
function estraiParametri_(html, marcatore) {
  var i = html.indexOf(marcatore);
  if (i < 0) return [];
  var prima = html.substring(Math.max(0, i - 3000), i + 200);
  // Provo gli ultimi oggetti "= {" prima del marcatore: quello giusto contiene riferimenti a campi (#id)
  var posizioni = [], re0 = /=\s*\{/g, p0;
  while ((p0 = re0.exec(prima)) !== null) posizioni.push(p0.index + p0[0].length - 1);
  for (var k = posizioni.length - 1; k >= 0 && k >= posizioni.length - 4; k--) {
    // Prendo solo il contenuto tra la graffa di apertura e la sua chiusura
    var da = posizioni[k] + 1, profondita = 1, fine = da;
    while (fine < prima.length && profondita > 0) {
      var ch = prima.charAt(fine);
      if (ch === '{') profondita++;
      else if (ch === '}') profondita--;
      fine++;
    }
    var oggetto = prima.substring(da, profondita === 0 ? fine - 1 : prima.length);
    var params = [], conCampi = false;
    var re = /([A-Za-z_]\w*)\s*:\s*([^,\n]+?)\s*(?:,|$|\n)/g, m;
    while ((m = re.exec(oggetto)) !== null) {
      var valore = m[2].trim();
      var idm = valore.match(/#([A-Za-z_]\w*)/);
      var lit = valore.match(/^(['"])(.*)\1$/) || valore.match(/^()(-?\d+(?:\.\d+)?)$/);
      if (idm) conCampi = true;
      params.push({ chiave: m[1], id: idm ? idm[1] : m[1], letterale: lit ? lit[2] : undefined });
    }
    if (conCampi) return params;
  }
  return [];
}

// Valori dei campi nascosti della pagina (es. cmd, wp_site_id) per i parametri che non calcoliamo noi
function predefinitiPagina_(params, html) {
  var pre = {};
  params.forEach(function (p) {
    var v = valoreCampo_(html, p.id);
    if (v !== '') pre[p.id] = v;
  });
  return pre;
}

// Ordine: valori nostri, poi costante scritta nel codice del sito, poi valore del campo nella pagina
function riempi_(params, valori, predefiniti) {
  var out = {};
  params.forEach(function (p) {
    if (valori.hasOwnProperty(p.id)) out[p.chiave] = valori[p.id];
    else if (valori.hasOwnProperty(p.chiave)) out[p.chiave] = valori[p.chiave];
    else if (p.letterale !== undefined) out[p.chiave] = p.letterale;
    else if (predefiniti && predefiniti.hasOwnProperty(p.id)) out[p.chiave] = predefiniti[p.id];
    else out[p.chiave] = '';
  });
  return out;
}

function opzioni_(html, id) {
  var m = html.match(new RegExp('<select[^>]*id=["\']' + id + '["\'][^>]*>([\\s\\S]*?)</select>', 'i'));
  if (!m) return [];
  var out = [], re = /<option[^>]*value=["']([^"']*)["'][^>]*>([\s\S]*?)<\/option>/gi, o;
  while ((o = re.exec(m[1])) !== null) out.push({ valore: o[1], testo: testo_(o[2]) });
  return out;
}

function valoreCampo_(html, id) {
  var tag = html.match(new RegExp('<input[^>]*id=["\']' + id + '["\'][^>]*>', 'i'));
  if (tag) {
    var v = tag[0].match(/value=["']([^"']*)["']/i);
    if (v) return v[1];
  }
  var sel = html.match(new RegExp('<select[^>]*id=["\']' + id + '["\'][\\s\\S]*?</select>', 'i'));
  if (sel) {
    var s = sel[0].match(/<option[^>]*value=["']([^"']*)["'][^>]*selected/i) ||
            sel[0].match(/<option[^>]*selected[^>]*value=["']([^"']*)["']/i);
    if (s) return s[1];
  }
  return '';
}

function stagioneAnno_() {
  var oggi = new Date();
  return oggi.getMonth() >= 6 ? oggi.getFullYear() : oggi.getFullYear() - 1; // la stagione parte a luglio
}

function idStagione_(html, id) {
  var anno = stagioneAnno_();
  var etichetta = String(anno).slice(2) + '/' + String(anno + 1).slice(2);
  var opt = opzioni_(html, id);
  var trovata = opt.filter(function (o) { return o.testo.indexOf(etichetta) >= 0; })[0];
  if (trovata) return trovata.valore;
  var preselezionata = valoreCampo_(html, id);
  if (preselezionata) return preselezionata;
  var primo = opt.filter(function (o) { return o.valore; })[0];
  if (primo) return primo.valore;
  throw new Error('stagione ' + etichetta + ' non trovata');
}

function righeTabella_(html) {
  var righe = String(html || '').match(/<tr[\s\S]*?<\/tr>/gi) || [];
  return righe.map(function (r) {
    return (r.match(/<t[dh][\s\S]*?<\/t[dh]>/gi) || []).map(function (c) {
      return testo_(c).replace(/\s*\n\s*/g, ' ').trim();
    });
  }).filter(function (c) { return c.length; });
}

function testo_(h) {
  var t = String(h)
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<\/(div|p|h[1-6]|li|tr)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ');
  t = decodifica_(t);
  return t.replace(/[ \t ]+/g, ' ').replace(/ *\n[ \n]*/g, '\n').trim();
}

function decodifica_(s) {
  var nomi = { nbsp: ' ', amp: '&', quot: '"', apos: "'", lt: '<', gt: '>',
    agrave: 'à', egrave: 'è', eacute: 'é', igrave: 'ì', ograve: 'ò', ugrave: 'ù',
    Agrave: 'À', Egrave: 'È', Eacute: 'É', deg: '°' };
  return s.replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(Number(n)); })
    .replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); })
    .replace(/&([A-Za-z]+);/g, function (m, n) { return nomi.hasOwnProperty(n) ? nomi[n] : m; });
}

function scriviGrezzo_(ss, nome, righe) {
  var sh = ss.getSheetByName(nome) || ss.insertSheet(nome);
  sh.clear();
  var larghezza = righe.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
  var dati = righe.map(function (r) {
    var c = r.slice();
    while (c.length < larghezza) c.push('');
    return c;
  });
  sh.getRange(1, 1, dati.length, larghezza).setValues(dati);
}


/* ---------- TRACCIA DELLE VARIAZIONI (foglio "Storico aggiornamenti") ---------- */

var FOGLIO_STORICO_AGG = 'Storico aggiornamenti';
var variazioniUltime_ = { Tecnici: [], Gare: [] };   // variazioni dell'aggiornamento in corso
var MAIL_AGG_MAX_RIGHE = 300;
var STORICO_AGG_MAX_PER_VOLTA = 1000;

function chiaveNome_(s) { return normalizza_(String(s || '')); }

function dataBreve_(v) {
  return v instanceof Date ? Utilities.formatDate(v, 'Europe/Rome', 'dd/MM/yyyy') : String(v === null || v === undefined ? '' : v).trim();
}

// Elenco tecnici com'è nel foglio adesso: chiave -> { nome, Artistico, Danza, Sincro }
function istantaneaTecnici_(sh) {
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (r) {
    var nome = (String(r[0] || '') + ' ' + String(r[1] || '')).trim();
    if (!nome) return;
    out[chiaveNome_(nome)] = { nome: nome, Artistico: String(r[2] || ''), Danza: String(r[3] || ''), Sincro: String(r[4] || '') };
  });
  return out;
}

function qualificheTesto_(p) {
  var t = ['Artistico', 'Danza', 'Sincro'].filter(function (d) { return p[d]; }).map(function (d) { return d + ': ' + p[d]; });
  return t.length ? t.join('; ') : 'nessuna qualifica';
}

// Restituisce righe [variazione, voce, dettaglio]
function variazioniTecnici_(prima, elenco) {
  var righe = [];
  var nuovi = {};
  elenco.forEach(function (p) { nuovi[chiaveNome_(p.nome)] = p; });
  if (!Object.keys(prima).length) return [['Primo caricamento', elenco.length + ' tecnici', 'Elenco caricato per la prima volta']];
  elenco.forEach(function (p) {
    var k = chiaveNome_(p.nome), v = prima[k];
    if (!v) { righe.push(['Aggiunto', p.nome, qualificheTesto_(p)]); return; }
    var diff = ['Artistico', 'Danza', 'Sincro'].filter(function (d) { return v[d] !== p[d]; }).map(function (d) {
      return d + ': ' + (v[d] || '—') + ' → ' + (p[d] || '—');
    });
    if (diff.length) righe.push(['Modificato', p.nome, diff.join('; ')]);
  });
  Object.keys(prima).forEach(function (k) {
    if (!nuovi[k]) righe.push(['Rimosso', prima[k].nome, qualificheTesto_(prima[k])]);
  });
  return righe;
}

// vecchie e nuove: righe del foglio Gare [nome, data, tipo, id, luogo, dataFine, dateTesto]
function variazioniGare_(vecchie, nuove) {
  function senzaData(n) { return String(n || '').replace(/\s*\(\d{2}\/\d{2}\/\d{4}\)\s*$/, ''); }
  function chiave(r) { return r[3] ? 'id' + String(r[3]) : 'n' + chiaveNome_(senzaData(r[0])) + '|' + dataBreve_(r[1]); }
  function descr(r) {
    var date = [dataBreve_(r[1]), dataBreve_(r[5])].filter(Boolean).join(' – ');
    return [date, r[2] ? 'Tipo: ' + r[2] : '', r[4], r[3] ? 'Id FISG ' + r[3] : ''].filter(Boolean).join(' · ');
  }
  var vec = {}, nuo = {};
  vecchie.forEach(function (r) { if (String(r[0] || '').trim()) vec[chiave(r)] = r; });
  nuove.forEach(function (r) { nuo[chiave(r)] = r; });
  if (!Object.keys(vec).length) return [['Primo caricamento', nuove.length + ' gare', 'Calendario caricato per la prima volta']];
  var righe = [];
  nuove.forEach(function (r) {
    var v = vec[chiave(r)];
    if (!v) { righe.push(['Aggiunto', senzaData(r[0]), descr(r)]); return; }
    var diff = [];
    if (chiaveNome_(senzaData(v[0])) !== chiaveNome_(senzaData(r[0]))) diff.push('Nome: ' + senzaData(v[0]) + ' → ' + senzaData(r[0]));
    if (dataBreve_(v[1]) !== dataBreve_(r[1]) || dataBreve_(v[5]) !== dataBreve_(r[5])) {
      diff.push('Date: ' + ([dataBreve_(v[1]), dataBreve_(v[5])].filter(Boolean).join(' – ') || '—') + ' → ' + ([dataBreve_(r[1]), dataBreve_(r[5])].filter(Boolean).join(' – ') || '—'));
    }
    // il tipo viene letto a poco a poco: un tipo che compare o sparisce non è una variazione vera
    if (v[2] && r[2] && String(v[2]) !== String(r[2])) diff.push('Tipo: ' + v[2] + ' → ' + r[2]);
    if (String(v[4] || '').trim() !== String(r[4] || '').trim()) diff.push('Luogo: ' + (String(v[4] || '').trim() || '—') + ' → ' + (String(r[4] || '').trim() || '—'));
    if (diff.length) righe.push(['Modificato', senzaData(r[0]), diff.join('; ')]);
  });
  Object.keys(vec).forEach(function (k) {
    if (!nuo[k]) righe.push(['Rimosso', senzaData(vec[k][0]), descr(vec[k])]);
  });
  return righe;
}

// Aggiunge le variazioni in coda al foglio (una riga per voce; nessuna riga se non è cambiato nulla)
function registraVariazioni_(ss, elenco, righe) {
  if (!righe || !righe.length) return;
  if (variazioniUltime_[elenco]) variazioniUltime_[elenco] = righe.slice();   // serve alla mail di riepilogo
  var sh = assicuraFoglio_(ss, FOGLIO_STORICO_AGG, ['Data e ora', 'Elenco', 'Variazione', 'Voce', 'Dettaglio']);
  var ora = new Date();
  var troncato = righe.length > STORICO_AGG_MAX_PER_VOLTA;
  var usate = troncato ? righe.slice(0, STORICO_AGG_MAX_PER_VOLTA) : righe;
  var valori = usate.map(function (r) {
    return [ora, elenco, r[0], pulisciTesto_(r[1], 200), pulisciTesto_(r[2], 400)];
  });
  if (troncato) valori.push([ora, elenco, 'Nota', 'Altre variazioni', (righe.length - STORICO_AGG_MAX_PER_VOLTA) + ' variazioni non elencate']);
  var inizio = sh.getLastRow() + 1;
  sh.getRange(inizio, 1, valori.length, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(inizio, 2, valori.length, 4).setNumberFormat('@');   // testo semplice: niente formule
  sh.getRange(inizio, 1, valori.length, 5).setValues(valori);
}


/* ---------- MAIL DI RIEPILOGO DOPO OGNI AGGIORNAMENTO ---------- */

function mailAggiornamento_(ss, testoEsiti, quando, attesaOre) {
  var dest = emailRegistro_();
  if (!dest) return;   // indirizzo non impostato: nessuna mail
  var esc = function (x) { return String(x === null || x === undefined ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var errore = /NON/.test(testoEsiti);
  var st = statoAggiornamento_(ss);
  var conta = function (elenco, tipo) { return elenco.filter(function (r) { return r[0] === tipo; }).length; };
  var blocchi = ['Tecnici', 'Gare'].map(function (nome) {
    var v = variazioniUltime_[nome] || [];
    var riga = nome + ': ' + (nome === 'Tecnici' ? st.tecnici : st.gare) + ' in elenco · ' +
      (v.length ? conta(v, 'Aggiunto') + ' aggiunti, ' + conta(v, 'Rimosso') + ' rimossi, ' + conta(v, 'Modificato') + ' modificati' : 'nessuna variazione');
    var testoRighe = v.slice(0, MAIL_AGG_MAX_RIGHE).map(function (r) { return '  ' + r[0] + ': ' + r[1] + (r[2] ? ' (' + r[2] + ')' : ''); });
    if (v.length > MAIL_AGG_MAX_RIGHE) testoRighe.push('  … altre ' + (v.length - MAIL_AGG_MAX_RIGHE) + ' variazioni nel foglio "' + FOGLIO_STORICO_AGG + '"');
    var htmlRighe = v.length ? '<ul>' + v.slice(0, MAIL_AGG_MAX_RIGHE).map(function (r) {
      return '<li><b>' + esc(r[0]) + '</b>: ' + esc(r[1]) + (r[2] ? ' <span style="color:#555">(' + esc(r[2]) + ')</span>' : '') + '</li>';
    }).join('') + (v.length > MAIL_AGG_MAX_RIGHE ? '<li>… altre ' + (v.length - MAIL_AGG_MAX_RIGHE) + ' variazioni nel foglio "' + esc(FOGLIO_STORICO_AGG) + '"</li>' : '') + '</ul>' : '';
    return { testo: [riga].concat(testoRighe).join('\n'), html: '<p><b>' + esc(riga) + '</b></p>' + htmlRighe };
  });
  var prossimo = attesaOre >= 24 * 30 ? 'tra circa 30 giorni' : (attesaOre >= 24 ? 'entro un giorno' : 'tra circa un\'ora');
  var oggetto = 'Aggiornamento tecnici e gare FISG - ' + (errore ? 'ATTENZIONE: problemi' : 'completato') + ' (' + quando + ')';
  var intro = 'Aggiornamento del ' + quando + '. Esito: ' + testoEsiti + '. Prossimo aggiornamento automatico: ' + prossimo + '.';
  MailApp.sendEmail({
    to: dest,
    subject: oggetto,
    body: intro + '\n\n' + blocchi.map(function (b) { return b.testo; }).join('\n\n'),
    htmlBody: '<h3>' + esc(oggetto) + '</h3><p>' + esc(intro) + '</p>' + blocchi.map(function (b) { return b.html; }).join('')
  });
}
