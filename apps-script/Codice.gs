/**
 * CONTROLLO QUALIFICHE TECNICI - Pattinaggio di figura
 *
 * Regole (modificabili nella scheda "Regole"):
 *  - Maestro di Base (MdB): Bronze; Silver solo con delega valida
 *  - 1° livello: Bronze, Silver, Gold; Elite solo con delega valida
 *  - 2°, 3° e 4° livello: tutti gli atleti
 *
 * Uso: eseguire "configura" su un foglio nuovo, oppure "applicaNuoveRegole" su un foglio già in uso.
 */

var FOGLIO = {
  CONTROLLO: 'Controllo',
  TECNICI: 'Tecnici',
  GARE: 'Gare',
  REGOLE: 'Regole',
  REGISTRO: 'Registro'
};

var DISCIPLINE = ['Artistico', 'Danza', 'Sincro'];
var TIPI_GARA = ['Sociale', 'Intersociale', 'Regionale', 'Interregionale', 'Nazionale', 'Internazionale'];
var FASCE = ['Bronze', 'Silver', 'Gold', 'Elite'];
var CATEGORIE = ['Pre Novice', 'Basic Novice', 'Intermediate Novice', 'Advanced Novice', 'Junior', 'Senior'];

// Celle della scheda Controllo
var CELLA = {
  RILEVATORE: 'B3',
  GARA: 'B4',
  TIPO: 'B5',
  TECNICO: 'B6',
  DISCIPLINA: 'B7',
  FASCIA: 'B8',
  CATEGORIA: 'B9',
  ATLETA: 'B10',
  QUALIFICA: 'B12',
  ESITO: 'B13',
  MOTIVO: 'B14',
  DELEGA: 'B15',
  REGISTRA: 'B16'
};

var INTESTAZIONE_REGOLE = ['Disciplina', 'Tipo gara', 'Fascia', 'Categoria', 'Livello minimo', 'Livello minimo con delega'];
var INTESTAZIONE_REGISTRO = ['Data e ora', 'Rilevatore', 'Gara', 'Tipo', 'Tecnico', 'Disciplina', 'Fascia',
  'Categoria', 'Atleta', 'Qualifica', 'Esito', 'Motivo', 'Delega (autocertificata)', 'Nota'];
var EMAIL_REGISTRO = ''; // di norma si imposta dal menu FISG > Configura web-app (non scrivere indirizzi qui se il codice è pubblico)

/* ---------- CONFIGURAZIONE ---------- */

// Crea le schede mancanti. Non sovrascrive i dati di quelle esistenti.
function configura() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  creaScheda_(ss, FOGLIO.TECNICI,
    ['Cognome', 'Nome', 'Artistico', 'Danza', 'Sincro', 'In regola (SI/NO)'],
    [
      ['Esempio', 'Anna', '2', '1', '', 'SI'],
      ['Esempio', 'Bruno', '1', '', '1', 'SI'],
      ['Esempio', 'Carla', 'MdB', '', '', 'SI'],
      ['Esempio', 'Dario', '3', '', '', 'NO']
    ]);

  creaScheda_(ss, FOGLIO.GARE,
    ['Nome gara', 'Data', 'Tipo', 'Id FISG', 'Luogo', 'Data fine', 'Date (testo FISG)'],
    [
      ['Prova Sociale', new Date(2027, 0, 9), 'Sociale', '', ''],
      ['Prova Regionale', new Date(2027, 0, 16), 'Regionale', '', ''],
      ['Prova Nazionale', new Date(2027, 0, 23), 'Nazionale', '', '']
    ]);

  creaScheda_(ss, FOGLIO.REGOLE, INTESTAZIONE_REGOLE, regoleIniziali_());
  creaScheda_(ss, FOGLIO.REGISTRO, INTESTAZIONE_REGISTRO, []);

  ss.getSheetByName(FOGLIO.TECNICI).getRange('C2:E').setNumberFormat('@');
  ss.getSheetByName(FOGLIO.GARE).getRange('C2:C').setDataValidation(lista_(TIPI_GARA, true));
  formattaRegole_(ss.getSheetByName(FOGLIO.REGOLE));

  creaControllo_(ss);
}

// Da eseguire su un foglio già in uso: riscrive la scheda Regole, aggiunge "Fascia" al Registro
// e ricostruisce la scheda Controllo. Tecnici, Gare e dati del Registro restano.
function applicaNuoveRegole() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sh = ss.getSheetByName(FOGLIO.REGOLE) || ss.insertSheet(FOGLIO.REGOLE);
  sh.clear();
  var regole = regoleIniziali_();
  sh.getRange(1, 1, 1, INTESTAZIONE_REGOLE.length).setValues([INTESTAZIONE_REGOLE]).setFontWeight('bold');
  sh.getRange(2, 1, regole.length, INTESTAZIONE_REGOLE.length).setNumberFormat('@').setValues(regole);
  sh.setFrozenRows(1);
  formattaRegole_(sh);

  var reg = ss.getSheetByName(FOGLIO.REGISTRO);
  if (reg && String(reg.getRange(1, 7).getValue()) !== 'Fascia') {
    reg.insertColumnAfter(6);
    reg.getRange(1, 7).setValue('Fascia').setFontWeight('bold');
  }
  if (reg && String(reg.getRange(1, 13).getValue()) !== INTESTAZIONE_REGISTRO[12]) {
    reg.getRange(1, 13).setValue(INTESTAZIONE_REGISTRO[12]).setFontWeight('bold');
  }
  if (reg) assicuraColonnaNota_(reg);

  creaControllo_(ss);
  ss.toast('Regole e scheda Controllo aggiornate.');
}

function creaScheda_(ss, nome, intestazioni, righe) {
  if (ss.getSheetByName(nome)) return;
  var sh = ss.insertSheet(nome);
  sh.getRange(1, 1, 1, intestazioni.length).setValues([intestazioni]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (righe.length) {
    var intervallo = sh.getRange(2, 1, righe.length, intestazioni.length);
    if (nome === FOGLIO.TECNICI || nome === FOGLIO.REGOLE) intervallo.setNumberFormat('@');
    intervallo.setValues(righe);
  }
  sh.autoResizeColumns(1, intestazioni.length);
}

function formattaRegole_(sh) {
  var ultima = Math.max(sh.getMaxRows(), 2);
  sh.getRange(2, 2, ultima - 1, 1).setDataValidation(lista_(['*'].concat(TIPI_GARA), true));
  sh.getRange(2, 3, ultima - 1, 1).setDataValidation(lista_(['*'].concat(FASCE), true));
  sh.getRange(2, 5, ultima - 1, 2).setDataValidation(lista_(['MdB', '1', '2', '3', '4'], true));
  sh.getRange('H1').setValue('Come funziona').setFontWeight('bold');
  sh.getRange('H2').setValue('* = qualsiasi valore. Se più regole valgono, prevale la più specifica.');
  sh.getRange('H3').setValue('"Livello minimo": livello che basta da solo (esito 🟢).');
  sh.getRange('H4').setValue('"Livello minimo con delega": livello che serve la delega, autocertificata dal tecnico (esito 🟡, la verifica spetta alla Federazione). Senza delega: 🔴.');
  sh.getRange('H5').setValue('Il 2°, 3° e 4° livello sono sempre validi per qualsiasi gara.');
  sh.autoResizeColumns(1, 6);
}

function creaControllo_(ss) {
  var sh = ss.getSheetByName(FOGLIO.CONTROLLO) || ss.insertSheet(FOGLIO.CONTROLLO, 0);
  sh.clear();
  sh.getRange('A1:B20').clearDataValidations();

  sh.getRange('A1').setValue('CONTROLLO TECNICO').setFontWeight('bold').setFontSize(14);
  var etichette = {
    A3: 'Rilevatore', A4: 'Gara', A5: 'Tipo gara', A6: 'Tecnico (cognome e nome)',
    A7: 'Disciplina', A8: 'Fascia (Bronze, Silver, Gold, Elite)', A9: 'Categoria (facoltativa)', A10: 'Atleta (facoltativo)',
    A12: 'Qualifica', A13: 'Esito', A14: 'Motivo', A15: 'Delega?', A16: 'Registra ✔'
  };
  Object.keys(etichette).forEach(function (c) {
    sh.getRange(c).setValue(etichette[c]).setFontWeight('bold');
  });

  ['B3', 'B4', 'B6', 'B7', 'B8', 'B9', 'B10'].forEach(function (c) {
    sh.getRange(c).setBackground('#fff2cc');
  });

  var gare = ss.getSheetByName(FOGLIO.GARE);
  sh.getRange(CELLA.GARA).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(gare.getRange('A2:A'), true).build());
  sh.getRange(CELLA.DISCIPLINA).setDataValidation(lista_(DISCIPLINE, false));
  sh.getRange(CELLA.FASCIA).setDataValidation(lista_(FASCE, false));
  sh.getRange(CELLA.CATEGORIA).setDataValidation(lista_(CATEGORIE, true));
  sh.getRange(CELLA.DELEGA).insertCheckboxes().setBackground('#fff2cc');
  sh.getRange(CELLA.REGISTRA).insertCheckboxes();

  sh.setColumnWidth(1, 230);
  sh.setColumnWidth(2, 260);
  sh.getRange('B3:B16').setWrap(true);
  aggiornaElencoTecnici_(ss);
  if (typeof scriviStatoNelFoglio_ === 'function') scriviStatoNelFoglio_(ss, sh); // ripristina la riga "Ultimo aggiornamento"
  ss.setActiveSheet(sh);
}

function regoleIniziali_() {
  // Disciplina, Tipo gara, Fascia, Categoria, Livello minimo, Livello minimo con delega (vuoto = la delega non basta)
  return [
    ['*', 'Sociale', '*', '*', 'MdB', ''],
    ['*', 'Intersociale', '*', '*', 'MdB', ''],
    ['*', '*', 'Bronze', '*', 'MdB', ''],
    ['*', '*', 'Silver', '*', '1', 'MdB'],
    ['*', '*', 'Gold', '*', '1', ''],
    ['*', '*', 'Elite', '*', '2', '1']
  ];
}

/* ---------- INTERAZIONE ---------- */

// Trigger installabile (creato dal proprietario con "bloccaFoglio"): gira con i permessi del proprietario,
// quindi può scrivere nelle celle e nelle schede protette anche quando a modificare è un altro utente.
function allaModifica(e) {
  if (!e || !e.range) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try {
    var sh = e.range.getSheet();
    var ss = e.source;
    if (sh.getName() !== FOGLIO.CONTROLLO) return;

    var cella = e.range.getA1Notation();

    if (cella === CELLA.REGISTRA) {
      if (e.range.getValue() === true) registra_(ss, sh);
      return;
    }

    if ([CELLA.GARA, CELLA.TECNICO, CELLA.DISCIPLINA, CELLA.FASCIA, CELLA.CATEGORIA, CELLA.DELEGA].indexOf(cella) >= 0) {
      controlla_(ss, sh);
    }
  } finally {
    lock.releaseLock();
  }
}

/* ---------- BLOCCO DEL FOGLIO ---------- */

function eProprietario_(ss) {
  var proprietario = ss.getOwner();
  if (!proprietario) return true; // unità condivisa: nessun proprietario singolo
  return Session.getEffectiveUser().getEmail() === proprietario.getEmail();
}

// Da eseguire UNA VOLTA dal proprietario (e di nuovo dopo aver cambiato la struttura del foglio).
// Tutte le schede diventano modificabili solo dal proprietario; in "Controllo" restano libere
// soltanto le celle da compilare. Crea anche il trigger che calcola l'esito per conto del proprietario.
function bloccaFoglio() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!eProprietario_(ss)) {
    SpreadsheetApp.getUi().alert('Solo il proprietario del foglio può bloccarlo.');
    return;
  }
  var libere = [CELLA.RILEVATORE, CELLA.GARA, CELLA.TECNICO, CELLA.DISCIPLINA, CELLA.FASCIA,
    CELLA.CATEGORIA, CELLA.ATLETA, CELLA.DELEGA, CELLA.REGISTRA];

  ss.getSheets().forEach(function (sh) {
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).concat(
      sh.getProtections(SpreadsheetApp.ProtectionType.RANGE)).forEach(function (p) { p.remove(); });

    var p = sh.protect().setDescription('Foglio bloccato: modificabile solo dal proprietario');
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
    if (sh.getName() === FOGLIO.CONTROLLO) {
      p.setUnprotectedRanges(libere.map(function (c) { return sh.getRange(c); }));
    }
  });

  // Trigger di modifica del proprietario (sostituisce l'eventuale precedente)
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'allaModifica') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('allaModifica').forSpreadsheet(ss).onEdit().create();

  ss.toast('Foglio bloccato: solo "Controllo" è modificabile, nelle celle da compilare.', 'Blocco', 8);
}

// Toglie il blocco (per manutenzione). Poi rieseguire "bloccaFoglio".
function sbloccaFoglio() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!eProprietario_(ss)) {
    SpreadsheetApp.getUi().alert('Solo il proprietario del foglio può sbloccarlo.');
    return;
  }
  ss.getSheets().forEach(function (sh) {
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).concat(
      sh.getProtections(SpreadsheetApp.ProtectionType.RANGE)).forEach(function (p) { p.remove(); });
  });
  ss.toast('Blocco rimosso. Ricordati di rieseguire "Blocca foglio" a fine modifiche.', 'Blocco', 8);
}

var ETICHETTE_ESITO = { VALIDO: '🟢 VALIDO', VERIFICARE: '🟡 VERIFICARE', 'NON VALIDO': '🔴 NON VALIDO' };
var COLORI_ESITO = { VALIDO: '#b6d7a8', VERIFICARE: '#ffe599', 'NON VALIDO': '#ea9999' };
var TIPI_SENZA_FASCIA = ['Sociale', 'Intersociale'];

// Valutazione di un tecnico per una gara. Usata dal foglio (scheda Controllo) e dalla web-app.
// p: { gara, tecnico, disciplina, fascia, categoria, delega }
function valutaRichiesta_(ss, p) {
  var gara = String(p.gara || '');
  var tipo = tipoGara_(ss, gara);
  var nome = String(p.tecnico || '').trim();
  var disciplina = String(p.disciplina || '');
  var fascia = String(p.fascia || '');
  var categoria = String(p.categoria || '');
  var trovati = nome ? cercaTecnico_(ss, nome) : [];

  var qualifica = '';
  if (trovati.length === 1) qualifica = descriviQualifiche_(trovati[0]);
  if (trovati.length > 1) qualifica = 'Più tecnici con questo nome';
  if (nome && !trovati.length) qualifica = 'Non trovato';

  // Nelle gare sociali e intersociali la fascia non serve; la categoria è sempre facoltativa
  var senzaFascia = TIPI_SENZA_FASCIA.indexOf(tipo) >= 0;
  if (!nome || !gara || !disciplina || (!senzaFascia && !fascia)) {
    return { tipo: tipo, qualifica: qualifica, esito: '', motivo: '', completo: false };
  }
  var richiesto = livelloRichiesto_(ss, disciplina, tipo, fascia, categoria);
  var r = valuta_(trovati, disciplina, richiesto, p.delega === true);
  return { tipo: tipo, qualifica: qualifica, esito: r.esito, motivo: r.motivo, completo: true };
}

function controlla_(ss, sh) {
  var v = function (c) { return sh.getRange(c).getValue(); };
  var r = valutaRichiesta_(ss, {
    gara: v(CELLA.GARA), tecnico: v(CELLA.TECNICO), disciplina: v(CELLA.DISCIPLINA),
    fascia: v(CELLA.FASCIA), categoria: v(CELLA.CATEGORIA), delega: v(CELLA.DELEGA) === true
  });
  sh.getRange(CELLA.TIPO).setValue(r.tipo);
  sh.getRange(CELLA.QUALIFICA).setValue(r.qualifica);

  var esito = sh.getRange(CELLA.ESITO);
  var motivo = sh.getRange(CELLA.MOTIVO);
  if (!r.completo) {
    esito.clearContent().setBackground(null);
    motivo.clearContent();
    return null;
  }
  esito.setValue(ETICHETTE_ESITO[r.esito]).setBackground(COLORI_ESITO[r.esito]);
  motivo.setValue(r.motivo);
  return r;
}

/* ---------- LOGICA DI CONTROLLO ---------- */

function valuta_(trovati, disciplina, richiesto, delega) {
  function res(esito, motivo) { return { esito: esito, motivo: motivo }; }
  function nomeLivello(g) { return g === 0 ? 'MdB' : g + '°'; }

  if (!trovati.length) return res('NON VALIDO', 'Tecnico non presente in elenco: controllare il nome.');
  if (trovati.length > 1) return res('VERIFICARE', 'Omonimia: identificare il tecnico corretto.');

  var t = trovati[0];
  if (t.inRegola === 'NO') return res('NON VALIDO', 'Tesseramento o aggiornamento non in regola.');

  var livello = grado_(t[disciplina]);
  // Il Maestro di Base è unico per tutte le discipline
  if (livello < 0 && DISCIPLINE.some(function (d) { return grado_(t[d]) === 0; })) livello = 0;
  if (livello < 0 && DISCIPLINE.some(function (d) { return eAspirante_(t[d]); })) return res('NON VALIDO', 'Aspirante Maestro di base: qualifica non ancora ottenuta.');
  if (livello < 0) return res('NON VALIDO', 'Nessuna qualifica registrata per ' + disciplina + '.');

  // 2°, 3° e 4° livello: tutti gli atleti
  if (livello >= 2) return res('VALIDO', 'Il 2°, 3° e 4° livello possono accompagnare tutti gli atleti.');

  if (!richiesto || !richiesto.livello) return res('VERIFICARE', 'Nessuna regola per questa combinazione (vedi scheda Regole).');
  var minimo = grado_(richiesto.livello);
  if (minimo < 0) return res('VERIFICARE', 'Livello minimo non leggibile nella scheda Regole.');
  if (livello >= minimo) return res('VALIDO', 'Qualifica adeguata.');

  var conDelega = richiesto.delega ? grado_(richiesto.delega) : -1;
  if (conDelega >= 0 && livello >= conDelega) {
    if (delega) return res('VERIFICARE', 'Con delega autocertificata dal tecnico: la validità della delega va verificata dalla Federazione.');
    return res('NON VALIDO', 'Serve una delega valida (spuntare "Delega?" se il tecnico la dichiara).');
  }
  return res('NON VALIDO', 'Richiesto almeno il livello ' + nomeLivello(minimo) + '.');
}

// Aspirante Maestro di base: non ha ancora la qualifica (conta come nessuna qualifica)
var ASPIRANTE = 'Aspirante Maestro di base';
function eAspirante_(valore) { return /aspirante/i.test(String(valore || '')); }

// MdB/Istruttore = 0, livelli 1-4; -1 = nessuna qualifica
function grado_(valore) {
  var v = String(valore === null || valore === undefined ? '' : valore).trim().toUpperCase();
  if (v === 'MDB' || v === 'ISTRUTTORE') return 0;
  return /^[1-4]$/.test(v) ? Number(v) : -1;
}

/* ---------- LETTURA DATI ---------- */

function normalizza_(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

function righe_(ss, nomeFoglio) {
  var sh = ss.getSheetByName(nomeFoglio);
  if (!sh || sh.getLastRow() < 2) return [];
  // Il registro ha sempre almeno 14 colonne (l'ultima è la Nota)
  var colonne = nomeFoglio === FOGLIO.REGISTRO ? Math.max(14, sh.getLastColumn()) : sh.getLastColumn();
  return sh.getRange(2, 1, sh.getLastRow() - 1, colonne).getValues();
}

function cercaTecnico_(ss, nome) {
  var cercato = normalizza_(nome);
  return righe_(ss, FOGLIO.TECNICI).filter(function (r) {
    return normalizza_(r[0] + ' ' + r[1]) === cercato || normalizza_(r[1] + ' ' + r[0]) === cercato;
  }).map(function (r) {
    return {
      Artistico: r[2], Danza: r[3], Sincro: r[4],
      inRegola: String(r[5] || '').trim().toUpperCase()
    };
  });
}

function descriviQualifiche_(t) {
  var parti = DISCIPLINE.filter(function (d) { return grado_(t[d]) >= 0; }).map(function (d) {
    return d + ': ' + (grado_(t[d]) === 0 ? 'MdB/Istruttore' : grado_(t[d]) + '° livello');
  });
  var aspirante = DISCIPLINE.some(function (d) { return eAspirante_(t[d]); });
  var testo = parti.length ? parti.join(' | ') : (aspirante ? ASPIRANTE + ' (nessuna qualifica)' : 'Nessuna qualifica');
  return t.inRegola === 'NO' ? testo + ' (NON in regola)' : testo;
}

function tipoGara_(ss, gara) {
  var riga = righe_(ss, FOGLIO.GARE).filter(function (r) { return String(r[0]) === gara; })[0];
  return riga ? String(riga[2]) : '';
}

// Cerca nella scheda Regole la regola più specifica per disciplina, tipo di gara, fascia e categoria.
// "*" o cella vuota = qualsiasi valore. Se più regole sono ugualmente specifiche prevale il livello più alto.
function livelloRichiesto_(ss, disciplina, tipo, fascia, categoria) {
  var valori = [disciplina, tipo, fascia, categoria];
  var migliore = null;

  righe_(ss, FOGLIO.REGOLE).forEach(function (r) {
    var specificita = 0, ok = true;
    for (var i = 0; i < 4 && ok; i++) {
      var cella = String(r[i] === null || r[i] === undefined ? '' : r[i]).trim();
      if (cella === '' || cella === '*') continue;
      if (i === 3 && !String(valori[3] || '').trim()) continue; // categoria non indicata: non influisce
      if (normalizza_(cella) === normalizza_(valori[i])) specificita++;
      else ok = false;
    }
    var livello = String(r[4] === null || r[4] === undefined ? '' : r[4]).trim();
    var delega = String(r[5] === null || r[5] === undefined ? '' : r[5]).trim();
    if (!ok || livello === '') return;

    var grado = grado_(livello);
    if (!migliore || specificita > migliore.specificita ||
        (specificita === migliore.specificita && grado > migliore.grado)) {
      migliore = { specificita: specificita, grado: grado, livello: livello, delega: delega };
    }
  });
  return migliore ? { livello: migliore.livello, delega: migliore.delega } : null;
}

function lista_(valori, consentiAltro) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(valori, true)
    .setAllowInvalid(consentiAltro)
    .build();
}

function aggiornaElencoTecnici_(ss) {
  var sh = ss.getSheetByName(FOGLIO.CONTROLLO);
  if (!sh) return;
  var nomi = righe_(ss, FOGLIO.TECNICI)
    .filter(function (r) { return r[0]; })
    .map(function (r) { return (r[0] + ' ' + r[1]).trim(); })
    .sort();
  var cella = sh.getRange(CELLA.TECNICO);
  if (!nomi.length) { cella.clearDataValidations(); return; }
  // Elenco in una colonna nascosta: nessun limite di 500 voci del menu
  if (sh.getMaxRows() < nomi.length) sh.insertRowsAfter(sh.getMaxRows(), nomi.length - sh.getMaxRows());
  sh.getRange('Z:Z').clearContent();
  var elenco = sh.getRange(1, 26, nomi.length, 1);
  elenco.setValues(nomi.map(function (n) { return [n]; }));
  sh.hideColumns(26);
  cella.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(elenco, true)
    .setAllowInvalid(true) // permette di registrare anche chi non è in elenco
    .build());
}

/* ---------- REGISTRO ---------- */

// Identificativo di una riga del Registro: data e ora (millisecondi) + tecnico. Serve a non modificare o cancellare
// per errore un'altra riga se nel frattempo le posizioni sono cambiate.
function chiaveRiga_(r) {
  var t = r[0] instanceof Date ? String(r[0].getTime()) : String(r[0]);
  return t + '|' + normalizza_(r[4]);
}

// Chiave per riconoscere i doppioni: stessa gara, tecnico, disciplina, fascia, categoria e atleta
function chiaveVoce_(gara, tecnico, disciplina, fascia, categoria, atleta) {
  return [gara, tecnico, disciplina, fascia, categoria, atleta].map(function (x) {
    return normalizza_(String(x === null || x === undefined ? '' : x));
  }).join('|');
}

// Le colonne del Registro sono 14: l'ultima, "Nota", è stata aggiunta dopo; se manca l'intestazione la scrive
function assicuraColonnaNota_(sh) {
  if (String(sh.getRange(1, 14).getValue()) !== 'Nota') sh.getRange(1, 14).setValue('Nota').setFontWeight('bold');
}

// Aggiunge una riga al Registro, salvo doppioni (stessa gara, tecnico, disciplina, fascia, categoria e atleta).
// d: { rilevatore, gara, tecnico, disciplina, fascia, categoria, atleta, delega, nota }; r: risultato di valutaRichiesta_.
// Restituisce { registrato: true, riga, chiave } oppure { registrato: false, quando } se già presente.
function inserisciRegistrazione_(ss, d, r) {
  var t = function (x) { return String(x === null || x === undefined ? '' : x); };
  var nuova = chiaveVoce_(d.gara, d.tecnico, d.disciplina, d.fascia, d.categoria, d.atleta);
  // con d.forza (conferma dell'utente) si registra anche se la voce esiste già
  var doppione = d.forza === true ? null : righe_(ss, FOGLIO.REGISTRO).filter(function (x) {
    return chiaveVoce_(x[2], x[4], x[5], x[6], x[7], x[8]) === nuova;
  })[0];
  if (doppione) {
    var quando = doppione[0] instanceof Date ? Utilities.formatDate(doppione[0], 'Europe/Rome', 'dd/MM/yyyy HH:mm') : t(doppione[0]);
    return { registrato: false, quando: quando };
  }
  var sh = ss.getSheetByName(FOGLIO.REGISTRO);
  assicuraColonnaNota_(sh);
  sh.appendRow([
    new Date(), t(d.rilevatore), t(d.gara), r.tipo, t(d.tecnico), t(d.disciplina), t(d.fascia), t(d.categoria),
    t(d.atleta), r.qualifica, ETICHETTE_ESITO[r.esito] || '', r.motivo, d.delega === true ? 'SI' : 'NO', t(d.nota)
  ]);
  // La chiave si ricava rileggendo la riga dal foglio, così coincide con quella usata poi per annullare o modificare
  var riga = sh.getLastRow();
  return { registrato: true, riga: riga, chiave: chiaveRiga_(sh.getRange(riga, 1, 1, 14).getValues()[0]) };
}

function registra_(ss, sh) {
  var v = function (c) { return sh.getRange(c).getValue(); };
  var r = controlla_(ss, sh);
  if (!r || !v(CELLA.RILEVATORE)) {
    sh.getRange(CELLA.REGISTRA).setValue(false);
    ss.toast('Compila rilevatore, gara, tecnico, disciplina e (se non è una gara intersociale) fascia.');
    return;
  }
  var esito = inserisciRegistrazione_(ss, {
    rilevatore: v(CELLA.RILEVATORE), gara: v(CELLA.GARA), tecnico: v(CELLA.TECNICO), disciplina: v(CELLA.DISCIPLINA),
    fascia: v(CELLA.FASCIA), categoria: v(CELLA.CATEGORIA), atleta: v(CELLA.ATLETA), delega: v(CELLA.DELEGA) === true
  }, r);
  if (!esito.registrato) {
    sh.getRange(CELLA.REGISTRA).setValue(false);
    ss.toast('Già registrato il ' + esito.quando + ' (stessa gara, tecnico e atleta): non aggiunto.', 'Doppione', 8);
    return;
  }
  // Gara, rilevatore, disciplina, fascia e categoria restano per il controllo successivo
  [CELLA.TECNICO, CELLA.ATLETA, CELLA.QUALIFICA, CELLA.MOTIVO].forEach(function (c) {
    sh.getRange(c).clearContent();
  });
  sh.getRange(CELLA.ESITO).clearContent().setBackground(null);
  sh.getRange(CELLA.DELEGA).setValue(false);
  sh.getRange(CELLA.REGISTRA).setValue(false);
  ss.toast('Registrato.');
}

/* ---------- MAIL ---------- */

function emailRegistro_() {
  return String(PropertiesService.getScriptProperties().getProperty('EMAIL_REGISTRO') || EMAIL_REGISTRO || '').trim();
}

// Invia a emailRegistro_() i tecnici registrati per la gara, con le informazioni della gara.
// Restituisce { n, destinatario }; in caso di problemi lancia un errore con un messaggio comprensibile.
function inviaMailGara_(ss, gara, destinatarioScelto) {
  var predefinito = emailRegistro_();
  var scelto = String(destinatarioScelto || '').trim();
  if (scelto && !/^[^\s@,;<>"']+@[^\s@,;<>"']+\.[^\s@,;<>"']{2,}$/.test(scelto)) {
    throw new Error('Indirizzo email non valido (ne serve uno solo).');
  }
  var destinatario = scelto || predefinito;
  if (!destinatario) throw new Error('Indirizzo email non impostato (menu FISG > Configura web-app).');
  // L'indirizzo predefinito resta sempre in copia (se è diverso dal destinatario)
  var copia = predefinito && predefinito.toLowerCase() !== destinatario.toLowerCase() ? predefinito : '';
  if (!gara) throw new Error('Seleziona prima la gara.');

  var righe = righe_(ss, FOGLIO.REGISTRO).filter(function (r) { return String(r[2]) === gara; });
  if (!righe.length) throw new Error('Nessun tecnico registrato per "' + gara + '".');

  var info = righe_(ss, FOGLIO.GARE).filter(function (r) { return String(r[0]) === gara; })[0] || [];
  var data = info[1] instanceof Date ? Utilities.formatDate(info[1], 'Europe/Rome', 'dd/MM/yyyy') : String(info[1] || '');
  var esc = function (x) {
    return String(x === null || x === undefined ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  };

  var intest = ['Data e ora', 'Rilevatore', 'Tecnico', 'Disciplina', 'Fascia', 'Categoria', 'Atleta', 'Qualifica', 'Esito', 'Motivo', 'Delega', 'Nota'];
  var celle = function (r) {
    var quando = r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Rome', 'dd/MM/yyyy HH:mm') : r[0];
    return [quando, r[1], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12] || 'NO', r[13] || ''];
  };
  var conta = { v: 0, g: 0, r: 0 };
  righe.forEach(function (r) {
    var e = String(r[10] || '');
    if (e.indexOf('🟢') === 0) conta.v++; else if (e.indexOf('🟡') === 0) conta.g++; else if (e.indexOf('🔴') === 0) conta.r++;
  });
  var riepilogo = 'Esiti: 🟢 ' + conta.v + ' validi · 🟡 ' + conta.g + ' da verificare · 🔴 ' + conta.r + ' non validi';
  var stile = 'border:1px solid #999;padding:4px 8px;font-size:13px;';
  var html = '<h3>Registro tecnici - ' + esc(gara) + '</h3>' +
    '<p><b>Data:</b> ' + esc(data) + '<br><b>Tipo:</b> ' + esc(info[2]) + '<br><b>Luogo:</b> ' + esc(info[4]) +
    (info[3] ? '<br><b>Id FISG:</b> ' + esc(info[3]) + ' (https://www.fisg.it/competition/?id=' + esc(info[3]) + ')' : '') +
    '<br><b>Tecnici registrati:</b> ' + righe.length + '</p>' +
    '<p style="font-size:15px"><b>' + esc(riepilogo) + '</b></p>' +
    '<table style="border-collapse:collapse">' +
    '<tr>' + intest.map(function (h) { return '<th style="' + stile + 'background:#eee">' + h + '</th>'; }).join('') + '</tr>' +
    righe.map(function (r) {
      return '<tr>' + celle(r).map(function (c) { return '<td style="' + stile + '">' + esc(c) + '</td>'; }).join('') + '</tr>';
    }).join('') + '</table>' +
    '<p>La delega è un\'autocertificazione del tecnico: la verifica spetta alla Federazione.</p>';

  var testo = 'Registro tecnici - ' + gara + ' (' + data + ')\n' + riepilogo + '\n' + righe.map(function (r) {
    return celle(r).join(' | ');
  }).join('\n');

  // Allegati: CSV (per Excel) e PDF (da stampare)
  var nomeBase = ('Registro ' + gara + (data ? ' ' + data : '')).replace(/[\/\\]/g, '-').replace(/[^A-Za-z0-9À-ÿ ._-]/g, '').replace(/\s+/g, ' ').trim().slice(0, 80) || 'Registro';
  var csvCella = function (c) {
    var t = String(c === null || c === undefined ? '' : c).replace(/\r?\n/g, ' ');
    if (/^[=+\-@\t]/.test(t)) t = "'" + t;
    return '"' + t.replace(/"/g, '""') + '"';
  };
  // i pallini colorati non si vedono in CSV e PDF: al loro posto resta il testo dell'esito
  var senzaEmoji = function (c) { return String(c === null || c === undefined ? '' : c).replace(/🟢|🟡|🔴/g, '').trim(); };
  var csv = '\ufeff' + [intest].concat(righe.map(celle)).map(function (r) { return r.map(function (c) { return csvCella(senzaEmoji(c)); }).join(';'); }).join('\r\n');
  var stilePdf = 'border:1px solid #999;padding:2px 4px;font-size:8px;';
  var htmlPdf = '<html><head><meta charset="utf-8"><style>@page{size:A4 landscape;margin:10mm}</style></head><body style="font-family:Arial,sans-serif">' +
    '<h3 style="margin:0 0 4px">Registro tecnici - ' + esc(gara) + '</h3>' +
    '<p style="font-size:10px;margin:0 0 6px">' + esc([data, info[2], info[4]].filter(String).join(' · ')) + '<br>Tecnici registrati: ' + righe.length +
    ' · Validi ' + conta.v + ' · Da verificare ' + conta.g + ' · Non validi ' + conta.r + '</p>' +
    '<table style="border-collapse:collapse;width:100%">' +
    '<tr>' + intest.map(function (h) { return '<th style="' + stilePdf + 'background:#eee">' + h + '</th>'; }).join('') + '</tr>' +
    righe.map(function (r) {
      return '<tr>' + celle(r).map(function (c, i) {
        var t = senzaEmoji(c), sfondo = '';
        if (i === 8) sfondo = t.indexOf('NON') === 0 ? 'background:#f4b6b6;' : t.indexOf('VERIFICARE') === 0 ? 'background:#fbe9a0;' : t.indexOf('VALIDO') === 0 ? 'background:#b9e5b9;' : '';
        var pallino = '';
        if (i === 8) {
          var col = t.indexOf('NON') === 0 ? '#d32f2f' : t.indexOf('VERIFICARE') === 0 ? '#f2b705' : t.indexOf('VALIDO') === 0 ? '#2e9e3a' : '';
          if (col) pallino = '<span style="background:' + col + ';color:' + col + ';">&nbsp;&nbsp;&nbsp;&nbsp;</span>&nbsp;';
        }
        return '<td style="' + stilePdf + sfondo + (i === 8 ? 'font-weight:bold;' : '') + '">' + pallino + esc(t) + '</td>';
      }).join('') + '</tr>';
    }).join('') + '</table>' +
    '<p style="font-size:8px">La delega è un\'autocertificazione del tecnico: la verifica spetta alla Federazione.</p></body></html>';
  var allegati = [Utilities.newBlob(csv, 'text/csv', nomeBase + '.csv')];
  try {
    allegati.push(Utilities.newBlob(htmlPdf, 'text/html', nomeBase + '.html').getAs('application/pdf').setName(nomeBase + '.pdf'));
  } catch (e) { /* se il PDF non si genera, la mail parte con testo e CSV */ }

  var invio = {
    to: destinatario,
    subject: 'Registro tecnici - ' + gara + (data ? ' (' + data + ')' : ''),
    body: testo,
    htmlBody: html,
    attachments: allegati
  };
  if (copia) invio.cc = copia;
  MailApp.sendEmail(invio);
  return { n: righe.length, destinatario: destinatario, copia: copia };
}

// Dal menu del foglio: invia la mail per la gara selezionata nella scheda Controllo.
function inviaRegistroMail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ctrl = ss.getSheetByName(FOGLIO.CONTROLLO);
  var gara = ctrl ? String(ctrl.getRange(CELLA.GARA).getValue()) : '';
  try {
    var r = inviaMailGara_(ss, gara);
    ss.toast('Mail inviata a ' + r.destinatario + ' (' + r.n + ' tecnici).');
  } catch (e) {
    SpreadsheetApp.getUi().alert(e.message);
  }
}
