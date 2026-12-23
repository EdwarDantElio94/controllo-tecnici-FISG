/* Controllo tecnici FISG - web-app. Dialoga con lo script Apps Script del foglio Google (vedi README). */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var stato = {
    codice: '', dati: null, gara: '', tecnico: '', disciplina: '', fascia: '', categoria: '',
    utente: '', chiusa: '', atleta: '', nota: '', delega: false, registro: [], ultima: null, risultato: null, nrControllo: 0, nrRegistro: 0, timer: null, occupato: false
  };

  /* ---------- utilità ---------- */

  /* ---------- impostazioni del dispositivo ---------- */

  var PREDEFINITE = {
    mantieni: { disciplina: true, fascia: true, categoria: true, atleta: false, delega: false, nota: false },
    testo: 'normale',
    nascondiGiorni: 30,   // 0 = mostra tutte le gare
    inattivita: 10,       // minuti prima della disconnessione automatica (0 = mai)
    tipi: null            // null = tutti i tipi; altrimenti elenco dei tipi mostrati ('' = tipo non noto)
  };
  var DIMENSIONI = { normale: '100%', grande: '118%', enorme: '135%' };
  var impostazioni = JSON.parse(JSON.stringify(PREDEFINITE));
  var bozza = null;   // modifiche in corso nella finestra Impostazioni: si applicano solo con OK

  function caricaImpostazioni() {
    try {
      var salvate = JSON.parse(memo('impostazioni') || '{}');
      if (salvate.mantieni) Object.keys(PREDEFINITE.mantieni).forEach(function (k) {
        if (typeof salvate.mantieni[k] === 'boolean') impostazioni.mantieni[k] = salvate.mantieni[k];
      });
      if (DIMENSIONI[salvate.testo]) impostazioni.testo = salvate.testo;
      if (typeof salvate.nascondiGiorni === 'number') impostazioni.nascondiGiorni = salvate.nascondiGiorni;
      if ([0, 2, 5, 10, 30, 60].indexOf(salvate.inattivita) >= 0) impostazioni.inattivita = salvate.inattivita;
      if (Array.isArray(salvate.tipi)) impostazioni.tipi = salvate.tipi;
    } catch (e) { /* impostazioni non leggibili: restano quelle predefinite */ }
    applicaDimensioneTesto();
  }

  function salvaImpostazioni() {
    memo('impostazioni', JSON.stringify(impostazioni));
  }

  function applicaDimensioneTesto() {
    document.documentElement.style.fontSize = DIMENSIONI[impostazioni.testo];
  }

  function memo(chiave, valore) {
    try {
      if (valore === undefined) return window.localStorage.getItem(chiave) || '';
      if (valore === null) window.localStorage.removeItem(chiave); else window.localStorage.setItem(chiave, valore);
    } catch (e) { /* archivio del browser non disponibile */ }
    return '';
  }

  function normalizza(s) {
    return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  }

  function avviso(testo, ms, etichetta, azione) {
    var el = $('avviso'), b = $('avvisoAzione');
    $('avvisoTesto').textContent = testo;
    b.hidden = !azione;
    b.onclick = null;
    if (azione) {
      b.textContent = etichetta;
      b.onclick = function () { el.hidden = true; clearTimeout(avviso.t); azione(); };
    }
    el.hidden = false;
    clearTimeout(avviso.t);
    avviso.t = setTimeout(function () { el.hidden = true; }, ms || 4000);
  }

  // chiave per confrontare i nomi indipendentemente da ordine, maiuscole e accenti
  function chiaveNome(s) { return normalizza(s).split(' ').sort().join(' '); }

  function formatoData(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? m[3] + '/' + m[2] + '/' + m[1] : '';
  }

  function api(azione, extra) {
    if (!window.CONFIG || !window.CONFIG.API_URL) {
      return Promise.reject(new Error('URL del servizio non impostato in config.js'));
    }
    var corpo = Object.assign({ azione: azione, codice: stato.codice, rilevatore: ($('rilevatore').value || '').trim() }, extra || {});
    // Testo semplice: evita la richiesta preliminare CORS, che Apps Script non gestisce
    return fetch(window.CONFIG.API_URL, { method: 'POST', body: JSON.stringify(corpo) })
      .then(function (r) {
        if (!r.ok) throw new Error('Servizio non raggiungibile (' + r.status + ')');
        return r.json();
      })
      .catch(function (e) { e.rete = true; throw e; })
      .then(function (r) {
        if (r.accessoNegato) { esci(); }
        return r;
      });
  }

  function occupato(si, bottone, testoAttivo) {
    stato.occupato = si;
    if (!bottone) return;
    if (si) { bottone.dataset.testo = bottone.textContent; bottone.textContent = testoAttivo; bottone.disabled = true; }
    else { bottone.textContent = bottone.dataset.testo || bottone.textContent; bottone.disabled = false; }
  }

  /* ---------- accesso ---------- */

  function entra(codice) {
    stato.codice = codice;
    $('erroreAccesso').hidden = true;
    var bottone = $('formAccesso').querySelector('button');
    occupato(true, bottone, 'Verifica…');
    return api('accesso').then(function (r) {
      occupato(false, bottone);
      if (!r.ok) {
        stato.codice = '';
        $('accesso').hidden = false;
        $('erroreAccesso').textContent = r.errore || 'Accesso non riuscito.';
        $('erroreAccesso').hidden = false;
        return;
      }
      if (!r.dati || !Array.isArray(r.dati.gare)) {
        // il servizio risponde "ok" ma senza i dati: quasi sempre Api.gs non aggiornato o distribuzione vecchia
        stato.codice = '';
        $('accesso').hidden = false;
        $('erroreAccesso').textContent = 'Risposta inattesa dal servizio (campi ricevuti: ' + Object.keys(r).join(', ') +
          '). Controlla che Api.gs sia aggiornato e che la distribuzione sia una "Nuova versione".';
        $('erroreAccesso').hidden = false;
        return;
      }
      memo('codice', codice);
      stato.dati = r.dati;
      stato.utente = r.utente || '';
      avvia();
    }).catch(function (e) {
      occupato(false, bottone);
      $('accesso').hidden = false;
      $('erroreAccesso').textContent = e.message;
      $('erroreAccesso').hidden = false;
    });
  }

  function esci() {
    memo('codice', null);
    stato.codice = '';
    stato.dati = null;
    stato.utente = '';
    stato.chiusa = '';
    $('codaBox').hidden = true;
    $('rilevatore').readOnly = false;
    $('app').hidden = true;
    $('bannerDati').hidden = true;
    stato.registro = [];
    stato.ultima = null;
    $('esci').hidden = true;
    $('apriImpostazioni').hidden = true;
    $('apriGuida').hidden = true;
    $('accesso').hidden = false;
    $('codice').value = '';
    $('codiceAdminRiapri').value = '';
  }

  /* ---------- interfaccia ---------- */

  function avvia() {
    ultimaAttivita = Date.now();
    $('apriImpostazioni').hidden = false;
    $('apriGuida').hidden = false;
    // alla prima entrata su questo dispositivo la guida si apre da sola
    if (!memo('guidaVista2')) { memo('guidaVista2', '1'); apriGuida(); }
    $('accesso').hidden = true;
    $('app').hidden = false;
    $('esci').hidden = false;

    riempiGare();
    segmenti('disciplina', stato.dati.discipline, 'disciplina');
    segmenti('fascia', stato.dati.fasce, 'fascia');
    riempiCategorie();
    $('rilevatore').value = memo('rilevatore');
    // con un codice personale il nome del rilevatore è quello del codice
    $('rilevatore').readOnly = !!stato.utente;
    if (stato.utente) $('rilevatore').value = stato.utente;
    $('emailDestinatario').value = memo('email');
    stato.disciplina = memo('disciplina');
    stato.fascia = memo('fascia');
    aggiornaSegmenti('disciplina');
    aggiornaSegmenti('fascia');
    mostraUltimoAggiornamento();
    mostraBanner();
    aggiornaFascia();
    mostraEsito(null);
    applicaLayout();
    sincronizzaChiusura();
    caricaRegistro();
    aggiornaCoda();
    inviaCoda();
  }

  function gareOrdinate() {
    return stato.dati.gare.slice().sort(function (a, b) { return (a.data || '').localeCompare(b.data || ''); });
  }

  // Gare da proporre nel menu, secondo le impostazioni (conclusione e tipo)
  function gareVisibili() {
    var limite = '';
    if (impostazioni.nascondiGiorni > 0) {
      var d = new Date();
      d.setDate(d.getDate() - impostazioni.nascondiGiorni);
      limite = d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
    }
    return gareOrdinate().filter(function (g) {
      var fine = g.dataFine || g.data;
      if (limite && fine && fine < limite) return false;
      if (impostazioni.tipi && impostazioni.tipi.indexOf(g.tipo || '') < 0) return false;
      return true;
    });
  }

  // "data inizio - data fine" (se la fine non è nota, solo l'inizio)
  function periodo(g) {
    var inizio = formatoData(g.data), fine = formatoData(g.dataFine);
    if (!inizio) return '';
    return fine ? inizio + ' - ' + fine : inizio;
  }

  function riempiGare() {
    var sel = $('gara');
    sel.textContent = '';
    var gare = gareVisibili();
    var oggi = new Date();
    var iso = oggi.getFullYear() + '-' + ('0' + (oggi.getMonth() + 1)).slice(-2) + '-' + ('0' + oggi.getDate()).slice(-2);
    var salvata = stato.gara || memo('gara');
    var predefinita = '';

    gare.forEach(function (g) {
      var o = document.createElement('option');
      o.value = g.nome;
      var p = periodo(g);
      o.textContent = (g.chiusa ? '🔒 ' : '') + (p ? p + ' - ' : '') + g.nome;
      sel.appendChild(o);
      if (!predefinita && (g.dataFine || g.data) >= iso) predefinita = g.nome;
    });
    if (!gare.length) {
      var vuota = document.createElement('option');
      vuota.value = '';
      vuota.textContent = 'Nessuna gara con questi filtri (vedi Impostazioni)';
      sel.appendChild(vuota);
    }
    var scelta = gare.some(function (g) { return g.nome === salvata; }) ? salvata : (predefinita || (gare[0] && gare[0].nome) || '');
    sel.value = scelta;
    stato.gara = scelta;
    mostraInfoGara();
  }

  function garaCorrente() {
    if (!stato.dati) return null;
    return stato.dati.gare.filter(function (g) { return g.nome === stato.gara; })[0] || null;
  }

  function mostraInfoGara() {
    var g = garaCorrente();
    var box = $('garaInfo');
    box.textContent = '';
    if (!g) return;
    var testo = [periodo(g), g.tipo ? 'Tipo: ' + g.tipo : 'Tipo non noto', g.luogo].filter(Boolean).join(' · ');
    box.title = testo;
    if (/^\d+$/.test(g.id || '')) {
      // la scritta apre la pagina della gara sul sito FISG
      var a = document.createElement('a');
      a.href = 'https://www.fisg.it/competition/?id=' + g.id;
      a.target = '_blank';
      a.rel = 'noopener';
      a.title = 'Apri la pagina della gara sul sito FISG';
      a.textContent = testo + ' ↗';
      box.appendChild(a);
    } else {
      box.textContent = testo;
    }
  }

  function segmenti(id, valori, chiave) {
    var box = $(id);
    box.textContent = '';
    valori.forEach(function (v) {
      var b = document.createElement('button');
      b.type = 'button';
      b.setAttribute('role', 'radio');
      b.setAttribute('aria-checked', 'false');
      b.dataset.valore = v;
      b.textContent = v;
      b.addEventListener('click', function () {
        stato[chiave] = v;
        memo(chiave, stato[chiave]);
        aggiornaSegmenti(id);
        pianificaControllo(0);
      });
      box.appendChild(b);
    });
  }

  function aggiornaSegmenti(id) {
    var attuale = stato[id];
    Array.prototype.forEach.call($(id).children, function (b) {
      b.setAttribute('aria-checked', b.dataset.valore === attuale ? 'true' : 'false');
    });
  }

  function riempiCategorie() {
    var sel = $('categoria');
    sel.textContent = '';
    ['', ...stato.dati.categorie].forEach(function (c) {
      var o = document.createElement('option');
      o.value = c;
      o.textContent = c || '— nessuna —';
      sel.appendChild(o);
    });
  }

  // Nelle gare sociali e intersociali la fascia non serve
  function senzaFascia() {
    var g = garaCorrente();
    return !!g && stato.dati.tipiSenzaFascia.indexOf(g.tipo) >= 0;
  }

  function aggiornaFascia() {
    $('bloccoFascia').hidden = senzaFascia();
  }

  /* ---------- suggerimenti per il nome del tecnico ---------- */

  var suggerimentoAttivo = -1;

  function corrispondenze(testo) {
    var parole = normalizza(testo).split(' ').filter(Boolean);
    if (!parole.length) return [];
    return stato.dati.tecnici.filter(function (n) {
      var nn = normalizza(n);
      return parole.every(function (p) { return nn.indexOf(p) >= 0; });
    }).slice(0, 8);
  }

  function nomeNoto(testo) {
    var n = normalizza(testo);
    var invertito = n.split(' ').reverse().join(' ');
    return stato.dati.tecnici.some(function (x) { var k = normalizza(x); return k === n || k === invertito; });
  }

  function mostraSuggerimenti() {
    var lista = $('suggerimenti');
    var trovati = corrispondenze($('tecnico').value);
    lista.textContent = '';
    suggerimentoAttivo = -1;
    if (!trovati.length || (trovati.length === 1 && normalizza(trovati[0]) === normalizza($('tecnico').value))) {
      lista.hidden = true;
      $('tecnico').setAttribute('aria-expanded', 'false');
      return;
    }
    trovati.forEach(function (n) {
      var li = document.createElement('li');
      li.setAttribute('role', 'option');
      li.textContent = n;
      var gia = giaRegistrato(n);
      if (gia) {
        var bd = document.createElement('span');
        bd.className = 'badge';
        bd.textContent = 'già registrato' + (gia > 1 ? ' (' + gia + ')' : '');
        li.appendChild(bd);
      }
      li.addEventListener('mousedown', function (ev) { ev.preventDefault(); scegliTecnico(n); });
      li.addEventListener('touchstart', function () { li.dataset.tocco = '1'; }, { passive: true });
      li.addEventListener('touchend', function (ev) { if (li.dataset.tocco) { ev.preventDefault(); scegliTecnico(n); } });
      lista.appendChild(li);
    });
    lista.hidden = false;
    $('tecnico').setAttribute('aria-expanded', 'true');
  }

  // quante volte il tecnico compare già nel registro della gara selezionata
  function giaRegistrato(nome) {
    var k = chiaveNome(nome);
    if (!k) return 0;
    return stato.registro.filter(function (x) { return chiaveNome(x.tecnico) === k; }).length;
  }

  function mostraNotaTecnico() {
    var n = giaRegistrato(stato.tecnico);
    var el = $('notaTecnico');
    el.hidden = !n;
    el.textContent = n ? '⚠ Già registrato in questa gara' + (n > 1 ? ' (' + n + ' volte)' : '') + ': controlla di non duplicare.' : '';
  }

  // Il pulsante compare solo se il nome scritto non corrisponde a nessun tecnico in elenco
  function aggiornaNonInElenco() {
    var nome = stato.tecnico.trim();
    var si = !!(stato.dati && stato.gara && !stato.chiusa && nome.length >= 3 && !corrispondenze(nome).length);
    $('nonInElenco').hidden = !si;
  }

  function registraNonInElenco() {
    var nome = stato.tecnico.trim();
    if (!nome || !window.confirm('"' + nome + '" non risulta in elenco.\nRegistrarlo comunque come 🔴 NON VALIDO (nota: "non in albo")?')) return;
    registra(false, true);
  }

  function chiudiSuggerimenti() {
    $('suggerimenti').hidden = true;
    $('tecnico').setAttribute('aria-expanded', 'false');
  }

  function scegliTecnico(nome) {
    $('tecnico').value = nome;
    stato.tecnico = nome;
    aggiornaNonInElenco();
    mostraNotaTecnico();
    chiudiSuggerimenti();
    pianificaControllo(0);
  }

  /* ---------- controllo ed esito ---------- */

  function pianificaControllo(ritardo) {
    clearTimeout(stato.timer);
    stato.risultato = null;
    abilitaRegistra(false);
    if (!stato.tecnico.trim()) { mostraEsito(null); return; }
    $('esito').classList.add('caricamento');
    stato.timer = setTimeout(controlla, ritardo === undefined ? 400 : ritardo);
  }

  function parametriControllo() {
    return {
      gara: stato.gara, tecnico: stato.tecnico.trim(), disciplina: stato.disciplina,
      fascia: senzaFascia() ? '' : stato.fascia, categoria: stato.categoria, delega: stato.delega
    };
  }

  function controlla() {
    var n = ++stato.nrControllo;
    api('controlla', parametriControllo()).then(function (r) {
      if (n !== stato.nrControllo) return; // risposta superata da una richiesta più recente
      $('esito').classList.remove('caricamento');
      if (!r.ok) { mostraEsito(null, r.errore); return; }
      stato.risultato = r.risultato;
      mostraEsito(r.risultato);
    }).catch(function (e) {
      if (n !== stato.nrControllo) return;
      $('esito').classList.remove('caricamento');
      var completo = stato.gara && stato.tecnico.trim() && stato.disciplina && (senzaFascia() || stato.fascia);
      if (e.rete && completo) { stato.risultato = { completo: true, offline: true }; mostraEsito(stato.risultato); return; }
      mostraEsito(null, e.rete ? 'Senza connessione: compila disciplina e fascia per mettere la registrazione in coda.' : e.message);
    });
  }

  function abilitaRegistra(si) {
    si = si && !stato.chiusa;
    $('registra').disabled = !si;
    $('registraAltro').disabled = !si;
  }

  var CLASSI = { 'VALIDO': 'valido', 'VERIFICARE': 'verificare', 'NON VALIDO': 'nonvalido' };
  var ETICHETTE = { 'VALIDO': '🟢 VALIDO', 'VERIFICARE': '🟡 VERIFICARE', 'NON VALIDO': '🔴 NON VALIDO' };

  function mostraEsito(r, errore) {
    var box = $('esito');
    box.className = 'esito';
    if (errore) {
      box.classList.add('vuoto');
      $('esitoQualifica').textContent = '';
      $('esitoTitolo').textContent = 'Errore';
      $('esitoMotivo').textContent = errore;
      abilitaRegistra(false);
      return;
    }
    if (!r) {
      box.classList.add('vuoto');
      $('esitoQualifica').textContent = '';
      $('esitoTitolo').textContent = "Compila i campi per vedere l'esito";
      $('esitoMotivo').textContent = '';
      abilitaRegistra(false);
      return;
    }
    if (r.offline) {
      box.classList.add('vuoto');
      $('esitoQualifica').textContent = '';
      $('esitoTitolo').textContent = '📡 Senza connessione';
      $('esitoMotivo').textContent = 'Puoi registrare lo stesso: va in coda e l\'esito si calcola appena torna la linea.';
      abilitaRegistra(true);
      return;
    }
    $('esitoQualifica').textContent = r.qualifica || '';
    if (!r.completo) {
      box.classList.add('vuoto');
      $('esitoTitolo').textContent = senzaFascia() ? 'Scegli la disciplina' : 'Scegli disciplina e fascia';
      $('esitoMotivo').textContent = '';
      abilitaRegistra(false);
      return;
    }
    box.classList.add(CLASSI[r.esito] || 'vuoto');
    $('esitoTitolo').textContent = ETICHETTE[r.esito] || r.esito;
    $('esitoMotivo').textContent = r.motivo;
    abilitaRegistra(true);
  }

  /* ---------- registrazione ---------- */

  // Azzera i campi che, secondo le impostazioni, non devono restare compilati
  function azzeraCampiDopoRegistrazione() {
    var m = impostazioni.mantieni;
    if (!m.atleta) { $('atleta').value = ''; stato.atleta = ''; }
    if (!m.nota) { $('nota').value = ''; stato.nota = ''; }
    if (!m.delega) { $('delega').checked = false; stato.delega = false; }
    if (!m.categoria) { $('categoria').value = ''; stato.categoria = ''; }
    if (!m.disciplina) { stato.disciplina = ''; memo('disciplina', null); aggiornaSegmenti('disciplina'); }
    if (!m.fascia) { stato.fascia = ''; memo('fascia', null); aggiornaSegmenti('fascia'); }
  }

  // Rimette nel modulo i dati di una registrazione (usato da "Annulla")
  function ripristinaModulo(p) {
    stato.tecnico = p.tecnico; $('tecnico').value = p.tecnico;
    stato.disciplina = p.disciplina; memo('disciplina', p.disciplina); aggiornaSegmenti('disciplina');
    stato.fascia = p.fascia; if (p.fascia) memo('fascia', p.fascia); aggiornaSegmenti('fascia');
    stato.categoria = p.categoria; $('categoria').value = p.categoria;
    stato.atleta = p.atleta; $('atleta').value = p.atleta;
    stato.nota = p.nota; $('nota').value = p.nota;
    stato.delega = !!p.delega; $('delega').checked = !!p.delega;
    mostraNotaTecnico();
    pianificaControllo(0);
  }

  function annullaUltima(u) {
    api('elimina', { gara: u.gara, voci: [{ riga: u.riga, chiave: u.chiave }] }).then(function (r) {
      if (!r.ok || !r.eliminate) {
        avviso('Non è stato possibile annullare (il registro è cambiato): controlla l\'elenco.', 6000);
      } else {
        if (stato.ultima === u) stato.ultima = null;
        if (u.gara === stato.gara) ripristinaModulo(u.p);
        avviso('Registrazione annullata.');
      }
      caricaRegistro();
    }).catch(function (e) { avviso(e.message, 6000); });
  }

  function registra(altro, nonInElenco, forza) {
    var rilevatore = $('rilevatore').value.trim();
    if (!rilevatore) { avviso('Indica il nome del rilevatore.'); $('rilevatore').focus(); return; }
    memo('rilevatore', rilevatore);
    var bottone = nonInElenco ? $('nonInElenco') : (altro ? $('registraAltro') : $('registra'));
    var testoPrima = bottone.textContent;
    occupato(true, bottone, 'Registro…');
    $('registra').disabled = true; $('registraAltro').disabled = true;
    var p = parametriControllo();
    p.atleta = $('atleta').value.trim();
    p.nota = $('nota').value.trim();
    p.rilevatore = rilevatore;
    if (nonInElenco) p.nonInElenco = true;
    if (forza) p.forza = true;
    function fine() {
      occupato(false, bottone);
      bottone.textContent = testoPrima;
      abilitaRegistra(!!stato.risultato);
      aggiornaNonInElenco();
    }
    function dopoRegistrazione() {
      if (altro) {
        // il tecnico resta: si cambia solo l'atleta (e la nota, se non va mantenuta)
        $('atleta').value = ''; stato.atleta = '';
        if (!impostazioni.mantieni.nota) { $('nota').value = ''; stato.nota = ''; }
        $('atleta').focus();
      } else {
        $('tecnico').value = '';
        stato.tecnico = '';
        azzeraCampiDopoRegistrazione();
        stato.risultato = null;
        mostraEsito(null);
        $('tecnico').focus();
      }
      mostraNotaTecnico();
      aggiornaNonInElenco();
    }
    api('registra', p).then(function (r) {
      fine();
      if (!r.ok) { avviso(r.errore || 'Registrazione non riuscita.', 6000); if (/chiusa/.test(r.errore || '')) { stato.chiusa = stato.chiusa || 'chiusa'; sincronizzaChiusura(); } return; }
      if (!r.registrato) {
        // voce identica già presente: si registra di nuovo solo se l'utente conferma
        if (window.confirm('Già registrato. Registrare di nuovo?\n(registrato il ' + r.quando + ')')) registra(altro, nonInElenco, true);
        return;
      }
      var u = { gara: p.gara, riga: r.riga, chiave: r.chiave, p: p };
      stato.ultima = u;
      avviso('Registrato: ' + p.tecnico, 10000, 'Annulla', function () { annullaUltima(u); });
      dopoRegistrazione();
      caricaRegistro();
      inviaCoda();
    }).catch(function (e) {
      fine();
      if (!e.rete) { avviso(e.message, 6000); return; }
      // senza connessione: la registrazione resta sul dispositivo e parte appena possibile
      var coda = leggiCoda();
      coda.push({ id: Date.now() + '-' + Math.random().toString(36).slice(2, 7), p: p });
      if (!salvaCoda(coda)) { avviso('Senza connessione e memoria del browser non disponibile: registrazione NON salvata.', 8000); return; }
      avviso('Senza connessione: registrazione in coda (' + coda.length + '). Parte da sola quando torna la linea.', 7000);
      dopoRegistrazione();
      aggiornaCoda();
    });
  }

  /* ---------- coda offline ---------- */

  var CODA = 'codaOffline';
  var invioCodaInCorso = false;

  function leggiCoda() {
    try { var c = JSON.parse(memo(CODA) || '[]'); return Array.isArray(c) ? c : []; } catch (e) { return []; }
  }

  function salvaCoda(c) {
    memo(CODA, c.length ? JSON.stringify(c) : null);
    return leggiCoda().length === c.length;
  }

  function aggiornaCoda() {
    var n = leggiCoda().length;
    $('codaBox').hidden = !n || !stato.dati;
    $('codaTesto').textContent = '⏳ ' + n + (n === 1 ? ' registrazione in attesa' : ' registrazioni in attesa') + ' di invio (salvate su questo dispositivo)';
  }

  function inviaCoda() {
    if (invioCodaInCorso || !stato.codice || !stato.dati || !leggiCoda().length) return Promise.resolve();
    invioCodaInCorso = true;
    var inviate = 0, rifiutate = [];
    function passo() {
      var coda = leggiCoda();
      if (!coda.length) return Promise.resolve();
      var v = coda[0];
      return api('registra', v.p).then(function (r) {
        if (r.accessoNegato) { var e = new Error('accesso'); e.rete = true; throw e; }
        if (r.ok) inviate++; else rifiutate.push(v.p.tecnico + ' (' + (r.errore || 'rifiutata') + ')');
        salvaCoda(leggiCoda().filter(function (x) { return x.id !== v.id; }));
        aggiornaCoda();
        return passo();
      });
    }
    return passo().catch(function () { /* ancora senza linea: restano in coda */ }).then(function () {
      invioCodaInCorso = false;
      aggiornaCoda();
      if (inviate || rifiutate.length) {
        avviso((inviate ? 'Inviate dalla coda: ' + inviate + '. ' : '') +
          (rifiutate.length ? 'Non accettate: ' + rifiutate.join('; ') + '.' : ''), rifiutate.length ? 12000 : 5000);
        caricaRegistro();
      }
    });
  }

  function svuotaCoda() {
    var n = leggiCoda().length;
    if (!n || !window.confirm('Eliminare le ' + n + ' registrazioni in attesa? Non verranno inviate.')) return;
    salvaCoda([]);
    aggiornaCoda();
  }

  /* ---------- registro ---------- */

  function aggiornaSelezione() {
    var n = document.querySelectorAll('#elencoRegistro input:checked').length;
    var b = $('eliminaSelezionate');
    b.disabled = n === 0;
    b.textContent = n ? 'Elimina le voci selezionate (' + n + ')' : 'Elimina le voci selezionate';
  }

  function classeEsito(x) { return x.esito.indexOf('🟢') === 0 ? 'valido' : x.esito.indexOf('🟡') === 0 ? 'verificare' : 'nonvalido'; }

  function passaFiltri(x) {
    var f = $('filtroEsito').value;
    if (f === 'delega') { if (x.delega !== 'SI') return false; }
    else if (f) {
      var c = f === 'VALIDO' ? 'valido' : f === 'VERIFICARE' ? 'verificare' : 'nonvalido';
      if (classeEsito(x) !== c) return false;
    }
    var q = normalizza($('cercaRegistro').value);
    if (!q) return true;
    var pagliaio = normalizza([x.tecnico, x.atleta, x.nota, x.rilevatore, x.disciplina, x.fascia, x.categoria].join(' '));
    return q.split(' ').every(function (parola) { return pagliaio.indexOf(parola) >= 0; });
  }

  function mostraRegistro() {
    aggiornaSelezione();
    var elenco = $('elencoRegistro');
    elenco.textContent = '';
    var tutte = stato.registro;
    var righe = tutte.filter(passaFiltri);
    var conteggio = { valido: 0, verificare: 0, nonvalido: 0 };
    tutte.forEach(function (x) { var k = classeEsito(x); if (conteggio[k] !== undefined) conteggio[k]++; });
    $('contatori').hidden = !tutte.length;
    $('contatori').textContent = tutte.length + (tutte.length === 1 ? ' registrato' : ' registrati') + ': 🟢 ' + conteggio.valido + ' · 🟡 ' + conteggio.verificare + ' · 🔴 ' + conteggio.nonvalido;
    $('titoloRegistro').textContent = 'Registrazioni' +
      (tutte.length ? ' (' + (righe.length === tutte.length ? tutte.length : righe.length + ' di ' + tutte.length) + ')' : '') +
      ' - ' + (stato.gara || '');
    if (!righe.length) {
      var vuoto = document.createElement('li');
      vuoto.textContent = tutte.length ? 'Nessuna voce corrisponde ai filtri.' : 'Nessun tecnico registrato per questa gara.';
      elenco.appendChild(vuoto);
      return;
    }
    righe.slice().reverse().forEach(function (x) {
      var li = document.createElement('li');
      li.dataset.riga = x.riga;
      li.className = 'con-selezione ' + classeEsito(x);
      var spunta = document.createElement('input');
      spunta.type = 'checkbox';
      spunta.dataset.riga = x.riga;
      spunta.dataset.chiave = x.chiave;
      spunta.setAttribute('aria-label', 'Seleziona ' + x.tecnico);
      spunta.hidden = !!stato.chiusa;
      spunta.addEventListener('change', aggiornaSelezione);
      var testo = document.createElement('div');
      testo.className = 'testo';
      var nome = document.createElement('div');
      nome.className = 'nome';
      nome.textContent = x.esito.split(' ')[0] + ' ' + x.tecnico;
      var d1 = document.createElement('div');
      d1.className = 'dettaglio';
      d1.textContent = [x.disciplina, x.fascia, x.categoria, x.atleta ? 'atleta: ' + x.atleta : '',
        x.delega === 'SI' ? 'con delega' : ''].filter(Boolean).join(' · ');
      var d2 = document.createElement('div');
      d2.className = 'dettaglio';
      d2.textContent = x.qualifica + ' — ' + x.ora + ' (' + x.rilevatore + ')';
      testo.appendChild(nome); testo.appendChild(d1); testo.appendChild(d2);
      if (x.nota) {
        var d3 = document.createElement('div');
        d3.className = 'nota-voce';
        d3.textContent = '📝 ' + x.nota;
        testo.appendChild(d3);
      }
      var mod = document.createElement('button');
      mod.type = 'button';
      mod.className = 'modifica';
      mod.textContent = 'Modifica';
      mod.hidden = !!stato.chiusa;
      mod.setAttribute('aria-label', 'Modifica la registrazione di ' + x.tecnico);
      mod.addEventListener('click', function () { apriModifica(x); });
      li.appendChild(spunta); li.appendChild(testo); li.appendChild(mod);
      elenco.appendChild(li);
    });
  }

  // Scarica il registro della gara (sempre, anche con la scheda nascosta: serve per i badge "già registrato")
  function caricaRegistro() {
    var gara = stato.gara;
    var n = ++stato.nrRegistro;
    $('titoloRegistro').textContent = 'Registrazioni - ' + (gara || '');
    if (!gara) { stato.registro = []; mostraRegistro(); return Promise.resolve(); }
    return api('registro', { gara: gara }).then(function (r) {
      if (n !== stato.nrRegistro) return;
      if (!r.ok) { avviso(r.errore || 'Registro non leggibile.', 5000); return; }
      stato.registro = r.righe || [];
      stato.chiusa = r.chiusa || '';
      var g = garaCorrente();
      if (g) g.chiusa = !!r.chiusa;
      sincronizzaChiusura();
      mostraRegistro();
      mostraNotaTecnico();
    }).catch(function (e) { if (n === stato.nrRegistro) avviso(e.message, 5000); });
  }

  /* ---------- gara chiusa ---------- */

  // Adegua l'interfaccia allo stato (aperta / chiusa) della gara selezionata
  function sincronizzaChiusura() {
    var g = stato.dati && garaCorrente();
    if (g && g.chiusa && !stato.chiusa) stato.chiusa = 'chiusa';
    var chiusa = !!stato.chiusa;
    var box = $('avvisoChiusa');
    box.hidden = !chiusa;
    box.textContent = chiusa ? '🔒 Gara chiusa' + (stato.chiusa !== 'chiusa' ? ' il ' + stato.chiusa : '') + ': il registro è in sola lettura.' : '';
    $('chiudiGara').disabled = chiusa;
    aggiornaNonInElenco();
    $('azzeraRegistro').disabled = chiusa;
    $('eliminaSelezionate').hidden = chiusa;
    abilitaRegistra(!!stato.risultato);
    // il lucchetto nel menu delle gare
    var sel = $('gara');
    Array.prototype.forEach.call(sel.options, function (o) {
      var gg = stato.dati && stato.dati.gare.filter(function (x) { return x.nome === o.value; })[0];
      var testo = o.textContent.replace(/^🔒 /, '');
      o.textContent = (gg && gg.chiusa ? '🔒 ' : '') + testo;
    });
  }

  function chiudiGara() {
    if (!stato.gara || stato.chiusa) return;
    var email = $('emailDestinatario').value.trim();
    if (email && !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(email)) {
      avviso('Indirizzo email non valido: ne serve uno solo.', 5000);
      $('emailDestinatario').focus();
      return;
    }
    if (leggiCoda().length && !window.confirm('Ci sono registrazioni ancora in attesa di invio su questo dispositivo: non sarebbero nel registro. Continuare lo stesso?')) return;
    if (!window.confirm('Inviare il registro di "' + stato.gara + '"' + (email ? ' a ' + email : '') +
      ' e CHIUDERE la gara?\n\nDopo la chiusura il registro è di sola lettura; solo l\'amministratore può riaprirlo.')) return;
    memo('email', email);
    var bottone = $('chiudiGara');
    occupato(true, bottone, 'Invio e chiusura…');
    var gara = stato.gara;
    api('chiudi', { gara: gara, destinatario: email }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { avviso(r.errore || 'Chiusura non riuscita.', 8000); return; }
      var g = stato.dati.gare.filter(function (x) { return x.nome === gara; })[0];
      if (g) g.chiusa = true;
      if (stato.gara === gara) stato.chiusa = r.chiusa || 'chiusa';
      stato.ultima = null;
      sincronizzaChiusura();
      avviso('Mail inviata a ' + r.destinatario + (r.copia ? ' (copia a ' + r.copia + ')' : '') + ' - ' + r.n + ' registrazioni. Gara chiusa.', 9000);
      caricaRegistro();
    }).catch(function (e) { occupato(false, bottone); avviso(e.message, 6000); });
  }

  /* ---------- riapertura di una gara chiusa (amministratore) ---------- */

  function messaggioRiapri(testo) {
    var el = $('riapriMsg');
    el.textContent = testo || '';
    el.hidden = !testo;
  }

  function riempiGareChiuse() {
    var sel = $('garaDaRiaprire');
    sel.textContent = '';
    var chiuse = (stato.dati ? stato.dati.gare : []).filter(function (g) { return g.chiusa; });
    chiuse.forEach(function (g) {
      var o = document.createElement('option');
      o.value = g.nome; o.textContent = (g.data ? formatoData(g.data) + ' - ' : '') + g.nome;
      sel.appendChild(o);
    });
    if (!chiuse.length) { var v = document.createElement('option'); v.value = ''; v.textContent = 'Nessuna gara chiusa'; sel.appendChild(v); }
    if (stato.gara && chiuse.some(function (g) { return g.nome === stato.gara; })) sel.value = stato.gara;
    $('riapriGara').disabled = !chiuse.length;
  }

  // aggiorna l'elenco delle gare chiuse (potrebbero essere state chiuse da un altro dispositivo)
  function aggiornaGareChiuse() {
    riempiGareChiuse();
    api('accesso').then(function (r) {
      if (!r.ok || !r.dati || !Array.isArray(r.dati.gare) || !stato.dati) return;
      var chiusa = {};
      r.dati.gare.forEach(function (g) { chiusa[g.nome] = !!g.chiusa; });
      stato.dati.gare.forEach(function (g) { if (chiusa[g.nome] !== undefined) g.chiusa = chiusa[g.nome]; });
      riempiGareChiuse();
    }).catch(function () { /* resta l'elenco già noto */ });
  }

  function riapriGara() {
    var gara = $('garaDaRiaprire').value;
    var codiceAdmin = $('codiceAdminRiapri').value;
    messaggioRiapri('');
    if (!gara) { messaggioRiapri('Nessuna gara da riaprire.'); return; }
    if (!codiceAdmin) { messaggioRiapri('Inserisci il codice amministratore.'); return; }
    if (!window.confirm('Riaprire la gara "' + gara + '"? Si potrà di nuovo registrare, modificare ed eliminare.')) return;
    var bottone = $('riapriGara');
    occupato(true, bottone, 'Riapro…');
    api('riapri', { gara: gara, codiceAdmin: codiceAdmin }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { messaggioRiapri(r.errore || 'Riapertura non riuscita.'); return; }
      $('codiceAdminRiapri').value = '';
      var g = stato.dati.gare.filter(function (x) { return x.nome === gara; })[0];
      if (g) g.chiusa = false;
      if (stato.gara === gara) stato.chiusa = '';
      sincronizzaChiusura();
      riempiGareChiuse();
      messaggioRiapri('Gara riaperta: ' + gara);
      if (stato.gara === gara) caricaRegistro();
    }).catch(function (e) { occupato(false, bottone); messaggioRiapri(e.message); });
  }

  /* ---------- disconnessione automatica per inattività ---------- */

  var ultimaAttivita = Date.now();
  var AVVISO_MS = 30000;
  var controlloInattivita = null;

  function segnaAttivita() {
    if ($('inattivo').open) return;   // con l'avviso aperto conta solo "Rimani connesso"
    ultimaAttivita = Date.now();
  }

  function chiudiDialogo(id) {
    var d = $(id);
    if (d.open) { if (d.close) d.close(); else d.removeAttribute('open'); }
  }

  function verificaInattivita() {
    var minuti = impostazioni.inattivita;
    if (!stato.codice || !stato.dati || !minuti) { chiudiDialogo('inattivo'); return; }
    var limite = minuti * 60000;
    var fermo = Date.now() - ultimaAttivita;
    if (fermo >= limite) {
      ['inattivo', 'impostazioni', 'guida', 'modificaVoce'].forEach(chiudiDialogo);
      esci();
      $('erroreAccesso').textContent = 'Disconnesso per inattività. Inserisci di nuovo il codice.';
      $('erroreAccesso').hidden = false;
      return;
    }
    if (fermo >= limite - AVVISO_MS) {
      var d = $('inattivo');
      if (!d.open) { if (d.showModal) d.showModal(); else d.setAttribute('open', ''); }
      $('inattivoTesto').textContent = 'Per inattività verrai disconnesso tra ' + Math.max(0, Math.ceil((limite - fermo) / 1000)) + ' secondi.';
    } else {
      chiudiDialogo('inattivo');
    }
  }

  function avviaControlloInattivita() {
    ['pointerdown', 'keydown', 'touchstart', 'scroll', 'input'].forEach(function (ev) {
      document.addEventListener(ev, segnaAttivita, { passive: true, capture: true });
    });
    $('restaConnesso').addEventListener('click', function () { chiudiDialogo('inattivo'); ultimaAttivita = Date.now(); });
    $('inattivo').addEventListener('cancel', function (ev) { ev.preventDefault(); chiudiDialogo('inattivo'); ultimaAttivita = Date.now(); });
    controlloInattivita = setInterval(verificaInattivita, 1000);
  }

  /* ---------- esportazione: CSV e PDF ---------- */

  var INTESTAZIONI = ['Data e ora', 'Rilevatore', 'Tecnico', 'Disciplina', 'Fascia', 'Categoria', 'Atleta', 'Qualifica', 'Esito', 'Motivo', 'Delega', 'Nota'];

  function celleVoce(x) {
    return [x.ora, x.rilevatore, x.tecnico, x.disciplina, x.fascia, x.categoria, x.atleta, x.qualifica, x.esito, x.motivo, x.delega, x.nota];
  }

  function nomeFile(estensione) {
    var base = ('Registro ' + stato.gara).replace(/[^\p{L}\p{N} ._-]/gu, '').replace(/\s+/g, ' ').trim().slice(0, 80) || 'Registro';
    return base + '.' + estensione;
  }

  function csvCella(x) {
    x = String(x === null || x === undefined ? '' : x);
    if (/^[=+\-@\t\r]/.test(x)) x = "'" + x;   // niente formule aprendo il file in Excel
    return '"' + x.replace(/"/g, '""') + '"';
  }

  function esportaCsv() {
    if (!stato.registro.length) { avviso('Nessuna registrazione da esportare.'); return; }
    var righe = [INTESTAZIONI].concat(stato.registro.map(celleVoce));
    var testo = '\ufeff' + righe.map(function (r) { return r.map(csvCella).join(';'); }).join('\r\n');
    var url = URL.createObjectURL(new Blob([testo], { type: 'text/csv;charset=utf-8' }));
    var a = document.createElement('a');
    a.href = url;
    a.download = nomeFile('csv');
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    avviso('Scaricato ' + a.download);
  }

  function stampaPdf() {
    if (!stato.registro.length) { avviso('Nessuna registrazione da stampare.'); return; }
    var area = $('areaStampa');
    area.textContent = '';
    var el = function (tag, testo, genitore) {
      var e = document.createElement(tag);
      if (testo !== undefined) e.textContent = testo;
      (genitore || area).appendChild(e);
      return e;
    };
    var g = garaCorrente() || {};
    var conta = { valido: 0, verificare: 0, nonvalido: 0 };
    stato.registro.forEach(function (x) { conta[classeEsito(x)]++; });
    el('h1', 'Registro tecnici - ' + stato.gara);
    el('p', [periodo(g), g.tipo ? 'Tipo: ' + g.tipo : '', g.luogo].filter(Boolean).join(' · '));
    el('p', 'Tecnici registrati: ' + stato.registro.length + ' (🟢 ' + conta.valido + ' · 🟡 ' + conta.verificare + ' · 🔴 ' + conta.nonvalido + ')' +
      (stato.chiusa ? ' · Gara chiusa' + (stato.chiusa !== 'chiusa' ? ' il ' + stato.chiusa : '') : ''));
    el('p', 'Stampato il ' + new Date().toLocaleString('it-IT') + '. La delega è un\'autocertificazione del tecnico: la verifica spetta alla Federazione.');
    var t = el('table');
    var tr = el('tr', undefined, el('thead', undefined, t));
    INTESTAZIONI.forEach(function (h) { el('th', h, tr); });
    var corpo = el('tbody', undefined, t);
    stato.registro.forEach(function (x) {
      var r = el('tr', undefined, corpo);
      celleVoce(x).forEach(function (c) { el('td', c, r); });
    });
    window.print();
  }

  /* ---------- gestione rilevatori ---------- */

  // Il codice amministratore, una volta riconosciuto valido, si cancella dal campo e resta solo in memoria
  // finché la sezione Rilevatori è aperta (serve per le operazioni successive); si perde chiudendo o cambiando sezione.
  var adminRil = '';
  var codiceDaCopiare = '';   // non viene mai mostrato: serve solo al pulsante Copia
  function codiceRil() { return adminRil || $('codiceAdminRil').value; }

  function erroreRil(testo) {
    var e = $('rilErrore');
    e.textContent = testo || '';
    e.hidden = !testo;
  }

  function chiudiPannelloRil() {
    adminRil = '';
    codiceDaCopiare = '';
    $('codiceAdminRil').value = '';
    $('rilPannello').hidden = true;
    $('rilNuovoCodice').hidden = true;
    $('elencoRilevatori').textContent = '';
    $('elencoStoricoRil').textContent = '';
    erroreRil('');
  }

  function mostraRilevatori(lista) {
    if (!Array.isArray(lista)) {
      erroreRil('Risposta inattesa dal servizio: probabilmente Api.gs non è aggiornato. Sostituiscilo in Apps Script e crea una nuova versione della distribuzione.');
      $('rilPannello').hidden = true;
      return false;
    }
    var el = $('elencoRilevatori');
    el.textContent = '';
    $('rilPannello').hidden = false;
    lista.forEach(function (x) {
      var li = document.createElement('li');
      li.className = 'rilevatore';
      var n = document.createElement('div');
      n.className = 'nome';
      n.textContent = x.nome;
      var st = document.createElement('span');
      st.className = 'stato-ril ' + (x.attivo ? 'attivo' : 'spento');
      st.textContent = x.attivo ? 'attivo' : x.scaduto ? 'scaduto' : 'disattivato';
      n.appendChild(st);
      var az = document.createElement('div');
      az.className = 'riga-azioni';
      var lab = document.createElement('label');
      lab.textContent = 'Scade il ';
      var data = document.createElement('input');
      data.type = 'date';
      data.value = x.scade || '';
      data.addEventListener('change', function () { operaRilevatore('scadenza', x, { scade: data.value }); });
      lab.appendChild(data);
      az.appendChild(lab);
      function bottone(testo, fn) {
        var b = document.createElement('button');
        b.type = 'button';
        b.textContent = testo;
        b.addEventListener('click', fn);
        az.appendChild(b);
      }
      bottone('Nuovo codice', function () {
        if (window.confirm('Generare un nuovo codice per ' + x.nome + '? Il vecchio smette di funzionare subito.')) operaRilevatore('rigenera', x, {});
      });
      bottone(x.disattivato ? 'Riattiva' : 'Disattiva', function () {
        if (!x.disattivato && x.nome === stato.utente && !window.confirm('Stai disattivando il tuo codice: verrai disconnesso. Continuare?')) return;
        operaRilevatore('attiva', x, { attivo: !!x.disattivato });
      });
      if (!x.attivo) bottone('Elimina', function () {
        if (window.confirm('Eliminare ' + x.nome + ' dall\'elenco?')) operaRilevatore('elimina', x, {});
      });
      li.appendChild(n); li.appendChild(az);
      el.appendChild(li);
    });
    return true;
  }

  // un'operazione sull'elenco dei rilevatori (serve il codice amministratore)
  function operaRilevatore(op, x, extra) {
    erroreRil('');
    var corpo = Object.assign({ op: op, codiceAdmin: codiceRil() }, extra || {});
    if (x) { corpo.riga = x.riga; corpo.nome = x.nome; }
    return api('rilevatore', corpo).then(function (r) {
      if (!r.ok) {
        erroreRil(r.errore || 'Operazione non riuscita.');
        if (/amministratore/.test(r.errore || '')) { adminRil = ''; $('rilPannello').hidden = true; } else caricaRilevatori(true);
        return;
      }
      if (!adminRil) { adminRil = $('codiceAdminRil').value; $('codiceAdminRil').value = ''; }
      if (op === 'crea' || op === 'rigenera') {
        $('rilNuovoMsg').textContent = (op === 'crea' ? 'Rilevatore creato: ' : 'Nuovo codice impostato per ') + (x ? x.nome : $('rilNome').value.trim()) + '.';
        codiceDaCopiare = r.codice || '';
        $('rilCopia').hidden = !codiceDaCopiare;
        $('rilCopia').textContent = '📋 Copia il codice';
        $('rilNuovoCodice').hidden = false;
      } else {
        codiceDaCopiare = '';
        $('rilNuovoCodice').hidden = true;
      }
      if (op === 'crea') { $('rilNome').value = ''; $('rilCodice').value = ''; $('rilScade').value = ''; }
      if (mostraRilevatori(r.rilevatori)) caricaStoricoRilevatori();
    }).catch(function (e) { erroreRil(e.message); });
  }

  function caricaRilevatori(silenzioso) {
    if (!silenzioso) erroreRil('');
    return api('rilevatori', { codiceAdmin: codiceRil() }).then(function (r) {
      if (!r.ok) { if (!silenzioso) { erroreRil(r.errore || 'Elenco non disponibile.'); $('rilPannello').hidden = true; } return; }
      // codice valido: si cancella dal campo
      if (!adminRil) { adminRil = $('codiceAdminRil').value; $('codiceAdminRil').value = ''; }
      if (mostraRilevatori(r.rilevatori)) caricaStoricoRilevatori();
    }).catch(function (e) { erroreRil(e.message); });
  }

  function caricaStoricoRilevatori() {
    var el = $('elencoStoricoRil');
    return api('storicoRil', { codiceAdmin: codiceRil() }).then(function (r) {
      el.textContent = '';
      if (!r.ok) return;
      if (!r.voci.length) { var v = document.createElement('li'); v.textContent = 'Nessuna operazione registrata.'; el.appendChild(v); return; }
      r.voci.forEach(function (x) {
        var li = document.createElement('li');
        var n = document.createElement('div'); n.className = 'nome'; n.textContent = x.azione + ' — ' + x.rilevatore;
        var d = document.createElement('div'); d.className = 'dettaglio';
        d.textContent = [x.ora, 'da ' + x.utente, x.dettaglio].filter(Boolean).join(' · ');
        li.appendChild(n); li.appendChild(d); el.appendChild(li);
      });
    }).catch(function () { /* l'elenco principale resta usabile */ });
  }

  function copiaCodice() {
    if (!codiceDaCopiare) return;
    var fatto = function () { $('rilCopia').textContent = '✓ Copiato'; };
    var alternativa = function () {
      // browser senza accesso agli appunti: copia tramite un campo temporaneo
      var t = document.createElement('textarea');
      t.value = codiceDaCopiare;
      t.style.position = 'fixed'; t.style.opacity = '0';
      $('impostazioni').appendChild(t);
      t.select();
      try { if (document.execCommand('copy')) fatto(); else $('rilCopia').textContent = 'Copia non riuscita: leggilo nel foglio'; } catch (e) { $('rilCopia').textContent = 'Copia non riuscita: leggilo nel foglio'; }
      t.remove();
    };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(codiceDaCopiare).then(fatto, alternativa);
    else alternativa();
  }

  /* ---------- storico ---------- */

  function mostraStorico(tutte) {
    var elenco = $('elencoStorico');
    elenco.textContent = '';
    api('storico', { gara: stato.gara, tutte: !!tutte }).then(function (r) {
      if (!r.ok) { avviso(r.errore || 'Storico non disponibile.', 6000); return; }
      if (!r.voci.length) { var v = document.createElement('li'); v.textContent = 'Nessuna operazione registrata.'; elenco.appendChild(v); return; }
      r.voci.forEach(function (x) {
        var li = document.createElement('li');
        var n = document.createElement('div'); n.className = 'nome'; n.textContent = x.azione + ' — ' + x.utente;
        var d = document.createElement('div'); d.className = 'dettaglio';
        d.textContent = [x.ora, tutte ? x.gara : '', x.dettaglio].filter(Boolean).join(' · ');
        li.appendChild(n); li.appendChild(d); elenco.appendChild(li);
      });
      if (r.totale > r.voci.length) {
        var piu = document.createElement('li'); piu.textContent = 'Mostrate le ultime ' + r.voci.length + ' di ' + r.totale + ' (le altre sono nel foglio "Storico").';
        elenco.appendChild(piu);
      }
    }).catch(function (e) { avviso(e.message, 6000); });
  }

  function mostraStoricoAgg() {
    var elenco = $('elencoStorico');
    elenco.textContent = '';
    api('storicoAgg', {}).then(function (r) {
      if (!r.ok || !r.voci) { avviso(r.errore || 'Storico non disponibile.', 6000); return; }
      if (!r.voci.length) { var v = document.createElement('li'); v.textContent = 'Nessuna variazione registrata: dopo il prossimo aggiornamento compariranno qui tecnici e gare aggiunti, rimossi o modificati.'; elenco.appendChild(v); return; }
      var simbolo = { 'Aggiunto': '➕ ', 'Rimosso': '➖ ', 'Modificato': '✏️ ' };
      r.voci.forEach(function (x) {
        var li = document.createElement('li');
        var n = document.createElement('div'); n.className = 'nome'; n.textContent = (simbolo[x.variazione] || '') + x.variazione + ' — ' + x.voce;
        var d = document.createElement('div'); d.className = 'dettaglio';
        d.textContent = [x.ora, x.elenco, x.dettaglio].filter(Boolean).join(' · ');
        li.appendChild(n); li.appendChild(d); elenco.appendChild(li);
      });
      if (r.totale > r.voci.length) {
        var piu = document.createElement('li'); piu.textContent = 'Mostrate le ultime ' + r.voci.length + ' di ' + r.totale + ' (le altre sono nel foglio "Storico aggiornamenti").';
        elenco.appendChild(piu);
      }
    }).catch(function (e) { avviso(e.message, 6000); });
  }

  /* ---------- modifica di una voce ---------- */

  var voceInModifica = null;

  function riempiSelect(sel, valori, vuoto) {
    sel.textContent = '';
    (vuoto !== undefined ? [''].concat(valori) : valori).forEach(function (v) {
      var o = document.createElement('option');
      o.value = v;
      o.textContent = v || vuoto;
      sel.appendChild(o);
    });
  }

  function apriModifica(x) {
    voceInModifica = x;
    riempiSelect($('mDisciplina'), stato.dati.discipline);
    riempiSelect($('mFascia'), stato.dati.fasce, '— nessuna —');
    riempiSelect($('mCategoria'), stato.dati.categorie, '— nessuna —');
    var dl = $('elencoTecniciM');
    if (!dl.children.length) stato.dati.tecnici.forEach(function (t) {
      var o = document.createElement('option'); o.value = t; dl.appendChild(o);
    });
    $('mTecnico').value = x.tecnico;
    $('mDisciplina').value = x.disciplina;
    $('mFascia').value = x.fascia || '';
    $('mCategoria').value = x.categoria || '';
    $('mAtleta').value = x.atleta || '';
    $('mNota').value = x.nota || '';
    $('mDelega').checked = x.delega === 'SI';
    $('mBloccoFascia').hidden = senzaFascia();
    $('mErrore').hidden = true;
    var d = $('modificaVoce');
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
  }

  function chiudiModifica() {
    var d = $('modificaVoce');
    if (d.close) d.close(); else d.removeAttribute('open');
    voceInModifica = null;
  }

  function salvaModifica(ev) {
    ev.preventDefault();
    var x = voceInModifica;
    if (!x) return;
    var bottone = $('mSalva');
    occupato(true, bottone, 'Salvo…');
    api('modifica', {
      gara: stato.gara, riga: x.riga, chiave: x.chiave,
      tecnico: $('mTecnico').value.trim(), disciplina: $('mDisciplina').value,
      fascia: senzaFascia() ? '' : $('mFascia').value, categoria: $('mCategoria').value,
      atleta: $('mAtleta').value.trim(), nota: $('mNota').value.trim(), delega: $('mDelega').checked
    }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { $('mErrore').textContent = r.errore || 'Modifica non riuscita.'; $('mErrore').hidden = false; return; }
      chiudiModifica();
      avviso('Registrazione modificata.');
      caricaRegistro();
    }).catch(function (e) { occupato(false, bottone); $('mErrore').textContent = e.message; $('mErrore').hidden = false; });
  }

  /* ---------- avviso sui dati FISG vecchi ---------- */

  var GIORNI_AVVISO = 35;

  function mostraBanner() {
    var box = $('bannerDati');
    var a = (stato.dati && stato.dati.aggiornamento) || {};
    var m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(a.quando || '');
    if (!m) {
      box.textContent = '⚠ Non risulta una data di aggiornamento di tecnici e gare: chiedi all\'amministratore di aggiornare i dati (Strumenti).';
      box.hidden = false;
      return;
    }
    var giorni = Math.floor((Date.now() - new Date(+m[3], +m[2] - 1, +m[1]).getTime()) / 86400000);
    if (giorni > GIORNI_AVVISO) {
      box.textContent = '⚠ Elenco tecnici e gare aggiornato il ' + m[1] + '/' + m[2] + '/' + m[3] + ' (' + giorni +
        ' giorni fa): chiedi all\'amministratore di aggiornarlo (Strumenti).';
      box.hidden = false;
    } else {
      box.hidden = true;
    }
  }

  function inviaMail() {
    if (!stato.gara) return;
    var email = $('emailDestinatario').value.trim();
    if (email && !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(email)) {
      avviso('Indirizzo email non valido: ne serve uno solo.', 5000);
      $('emailDestinatario').focus();
      return;
    }
    if (!window.confirm('Inviare via mail il registro di "' + stato.gara + '"' + (email ? ' a ' + email : '') + '?')) return;
    memo('email', email);
    var bottone = $('inviaMail');
    occupato(true, bottone, 'Invio…');
    api('mail', { gara: stato.gara, destinatario: email }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { avviso(r.errore || 'Invio non riuscito.', 6000); return; }
      avviso('Mail inviata a ' + r.destinatario + (r.copia ? ' (copia a ' + r.copia + ')' : '') + ' - ' + r.n + ' registrazioni.', 7000);
    }).catch(function (e) { occupato(false, bottone); avviso(e.message, 6000); });
  }

  /* ---------- eliminazione ---------- */

  function eliminaSelezionate() {
    var spunte = Array.prototype.slice.call(document.querySelectorAll('#elencoRegistro input:checked'));
    if (!spunte.length) return;
    if (!window.confirm('Eliminare definitivamente ' + spunte.length + (spunte.length === 1 ? ' voce' : ' voci') + ' dal registro?')) return;
    var bottone = $('eliminaSelezionate');
    occupato(true, bottone, 'Elimino…');
    api('elimina', {
      gara: stato.gara,
      voci: spunte.map(function (c) { return { riga: Number(c.dataset.riga), chiave: c.dataset.chiave }; })
    }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { avviso(r.errore || 'Eliminazione non riuscita.', 6000); return; }
      avviso('Eliminate: ' + r.eliminate + (r.saltate ? ' (non eliminate ' + r.saltate + ': il registro era cambiato, controlla l\'elenco)' : ''), 6000);
      caricaRegistro();
    }).catch(function (e) { occupato(false, bottone); avviso(e.message, 6000); });
  }

  function azzeraRegistro() {
    var codiceAdmin = $('codiceAdminReset').value;
    if (!codiceAdmin) { avviso('Inserisci il codice amministratore.'); return; }
    if (!window.confirm('Azzerare DEFINITIVAMENTE il registro di "' + stato.gara + '"? L\'operazione non si può annullare.')) return;
    var bottone = $('azzeraRegistro');
    occupato(true, bottone, 'Azzero…');
    api('reset', { gara: stato.gara, codiceAdmin: codiceAdmin }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { avviso(r.errore || 'Azzeramento non riuscito.', 6000); return; }
      $('codiceAdminReset').value = '';
      chiudiImpostazioni();
      avviso('Registro azzerato: ' + r.eliminate + ' voci eliminate.', 6000);
      caricaRegistro();
    }).catch(function (e) { occupato(false, bottone); avviso(e.message, 6000); });
  }

  /* ---------- dati FISG ---------- */

  function mostraUltimoAggiornamento() {
    var a = stato.dati.aggiornamento || {};
    var righe = [];
    righe.push('Tecnici in elenco: ' + (a.tecnici || 0) + ' · Gare: ' + (a.gare || 0) +
      (a.senzaTipo ? ' (tipo non noto per ' + a.senzaTipo + ')' : ''));
    righe.push(a.quando
      ? 'Ultimo aggiornamento: ' + a.quando
      : 'Ultimo aggiornamento: non ancora registrato (compare dopo il prossimo aggiornamento)');
    if (a.esito && /NON/.test(a.esito)) righe.push('Esito: ' + a.esito);
    $('ultimoAggiornamento').textContent = righe.join('\n');
  }

  function aggiornaDati() {
    var codiceAdmin = $('codiceAdmin').value;
    if (!codiceAdmin) { avviso('Inserisci il codice amministratore.'); return; }
    var bottone = $('aggiornaDati');
    occupato(true, bottone, 'Aggiornamento in corso (può richiedere qualche minuto)…');
    api('aggiorna', { codiceAdmin: codiceAdmin }).then(function (r) {
      occupato(false, bottone);
      if (!r.ok) { avviso(r.errore || 'Aggiornamento non riuscito.', 6000); return; }
      $('codiceAdmin').value = '';
      avviso(r.esito || 'Aggiornato.', 8000);
      return api('accesso').then(function (a) {
        if (a.ok) { stato.dati = a.dati; mostraUltimoAggiornamento(); mostraBanner(); riempiGare(); aggiornaFascia(); }
      });
    }).catch(function (e) { occupato(false, bottone); avviso(e.message, 6000); });
  }

  /* ---------- schede ---------- */

  var desktop = window.matchMedia('(min-width: 1100px)');

  // Su computer le tre sezioni sono sempre visibili, affiancate
  function applicaLayout() {
    if (!stato.dati) return;
    if (desktop.matches) {
      ['controllo', 'registro', 'dati'].forEach(function (t) { $('tab-' + t).hidden = false; });
    } else {
      mostraScheda('controllo');
    }
  }

  function mostraScheda(nome) {
    if (desktop.matches) return;
    ['controllo', 'registro', 'dati'].forEach(function (t) { $('tab-' + t).hidden = t !== nome; });
    Array.prototype.forEach.call(document.querySelectorAll('.schede button'), function (b) {
      b.setAttribute('aria-selected', b.dataset.tab === nome ? 'true' : 'false');
    });
    if (nome === 'registro' && !stato.registro.length) caricaRegistro();
  }

  /* ---------- tema chiaro / scuro ---------- */

  var temaScuroSistema = window.matchMedia('(prefers-color-scheme: dark)');

  function temaAttuale() {
    var t = document.documentElement.getAttribute('data-tema');
    return t === 'chiaro' || t === 'scuro' ? t : (temaScuroSistema.matches ? 'scuro' : 'chiaro');
  }

  function mostraTema() {
    var scuro = temaAttuale() === 'scuro';
    $('tema').textContent = scuro ? '☀️ Chiaro' : '🌙 Scuro';
    $('tema').setAttribute('aria-label', scuro ? 'Passa al tema chiaro' : 'Passa al tema scuro');
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', scuro ? '#0f141b' : '#1f3a5f');
  }

  function cambiaTema() {
    var nuovo = temaAttuale() === 'scuro' ? 'chiaro' : 'scuro';
    document.documentElement.setAttribute('data-tema', nuovo);
    memo('tema', nuovo);
    mostraTema();
  }

  /* ---------- finestra delle impostazioni ---------- */

  function riempiFiltroTipi() {
    var box = $('filtroTipi');
    box.textContent = '';
    var presenti = {};
    stato.dati.gare.forEach(function (g) { presenti[g.tipo || ''] = true; });
    var tutti = ['Sociale', 'Intersociale', 'Regionale', 'Interregionale', 'Nazionale', 'Internazionale', ''];
    tutti.filter(function (t) { return presenti[t]; }).forEach(function (t) {
      var l = document.createElement('label');
      l.className = 'spunta';
      var c = document.createElement('input');
      c.type = 'checkbox';
      c.dataset.tipo = t;
      c.checked = !bozza.tipi || bozza.tipi.indexOf(t) >= 0;
      c.addEventListener('change', cambiaFiltroTipi);
      l.appendChild(c);
      l.appendChild(document.createTextNode(' ' + (t || 'Tipo non noto')));
      box.appendChild(l);
    });
  }

  function cambiaFiltroTipi() {
    var spunte = Array.prototype.slice.call($('filtroTipi').querySelectorAll('input'));
    var attivi = spunte.filter(function (c) { return c.checked; }).map(function (c) { return c.dataset.tipo; });
    bozza.tipi = attivi.length === spunte.length ? null : attivi;
  }

  function aggiornaElencoGare() {
    var prima = stato.gara;
    riempiGare();
    aggiornaFascia();
    if (stato.gara !== prima) {
      memo('gara', stato.gara);
      pianificaControllo(0);
      stato.chiusa = '';
      sincronizzaChiusura();
      caricaRegistro();
    }
  }

  function aggiornaSegmentoTesto() {
    Array.prototype.forEach.call($('dimensioneTesto').children, function (b) {
      b.setAttribute('aria-checked', b.dataset.testo === bozza.testo ? 'true' : 'false');
    });
  }

  function apriGuida() {
    var d = $('guida');
    if (d.open) return;
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
  }

  function mostraSezione(nome) {
    if (nome !== 'rilevatori') chiudiPannelloRil();
    Array.prototype.forEach.call(document.querySelectorAll('.imp-menu button'), function (b) {
      b.setAttribute('aria-selected', b.dataset.sez === nome ? 'true' : 'false');
    });
    Array.prototype.forEach.call(document.querySelectorAll('.imp-sez'), function (sez) {
      sez.hidden = sez.dataset.sez !== nome;
    });
    $('formImpostazioni').querySelector('.imp-pagine').scrollTop = 0;
    if (nome === 'storico') mostraStorico(false);
    if (nome === 'avanzate') { messaggioRiapri(''); aggiornaGareChiuse(); }
  }

  function chiudiImpostazioni() {
    var d = $('impostazioni');
    if (d.close) d.close(); else d.removeAttribute('open');
  }

  function apriImpostazioni() {
    bozza = JSON.parse(JSON.stringify(impostazioni));
    Array.prototype.forEach.call(document.querySelectorAll('[data-mantieni]'), function (c) {
      c.checked = !!bozza.mantieni[c.dataset.mantieni];
    });
    $('nascondiGare').value = String(bozza.nascondiGiorni);
    $('inattivita').value = String(bozza.inattivita);
    messaggioRiapri('');
    aggiornaSegmentoTesto();
    riempiFiltroTipi();
    $('azzeraRegistro').disabled = !!stato.chiusa;
    mostraSezione('generale');
    var d = $('impostazioni');
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
  }

  // OK: applica e salva; Annulla / ✕ / Esc: scarta
  function confermaImpostazioni() {
    impostazioni = bozza;
    bozza = null;
    salvaImpostazioni();
    applicaDimensioneTesto();
    aggiornaElencoGare();
    chiudiImpostazioni();
    avviso('Modifiche salvate');
  }

  function collegaImpostazioni() {
    $('apriImpostazioni').addEventListener('click', apriImpostazioni);
    $('apriGuida').addEventListener('click', apriGuida);
    $('salvaImpostazioni').addEventListener('click', confermaImpostazioni);
    $('annullaImpostazioni').addEventListener('click', chiudiImpostazioni);
    $('impChiudi').addEventListener('click', chiudiImpostazioni);
    $('impostazioni').addEventListener('close', function () { bozza = null; });
    Array.prototype.forEach.call(document.querySelectorAll('.imp-menu button'), function (b) {
      b.addEventListener('click', function () { mostraSezione(b.dataset.sez); });
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-mantieni]'), function (c) {
      c.addEventListener('change', function () { bozza.mantieni[c.dataset.mantieni] = c.checked; });
    });
    Array.prototype.forEach.call($('dimensioneTesto').children, function (b) {
      b.addEventListener('click', function () {
        bozza.testo = b.dataset.testo;
        aggiornaSegmentoTesto();
      });
    });
    $('nascondiGare').addEventListener('change', function () { bozza.nascondiGiorni = Number(this.value); });
    $('inattivita').addEventListener('change', function () { bozza.inattivita = Number(this.value); });
    $('riapriGara').addEventListener('click', riapriGara);
  }

  /* ---------- eventi ---------- */

  function collega() {
    collegaImpostazioni();
    $('tema').addEventListener('click', cambiaTema);
    temaScuroSistema.addEventListener('change', mostraTema);
    mostraTema();
    $('formAccesso').addEventListener('submit', function (ev) {
      ev.preventDefault();
      var c = $('codice').value.trim();
      if (c) entra(c);
    });
    $('esci').addEventListener('click', esci);

    $('gara').addEventListener('change', function () {
      stato.gara = this.value;
      memo('gara', stato.gara);
      mostraInfoGara();
      aggiornaFascia();
      pianificaControllo(0);
      stato.registro = [];
      stato.chiusa = '';
      sincronizzaChiusura();
      caricaRegistro();
    });

    $('tecnico').addEventListener('input', function () {
      stato.tecnico = this.value;
      mostraNotaTecnico();
      mostraSuggerimenti();
      aggiornaNonInElenco();
      // Il controllo parte da solo solo se il nome è in elenco; per un nome non in elenco serve Invio o uscire dal campo
      if (nomeNoto(this.value)) pianificaControllo(500); else { stato.risultato = null; abilitaRegistra(false); mostraEsito(null); }
    });
    $('tecnico').addEventListener('keydown', function (ev) {
      var voci = $('suggerimenti').children;
      if (ev.key === 'ArrowDown' && voci.length) {
        ev.preventDefault();
        suggerimentoAttivo = Math.min(voci.length - 1, suggerimentoAttivo + 1);
      } else if (ev.key === 'ArrowUp' && voci.length) {
        ev.preventDefault();
        suggerimentoAttivo = Math.max(0, suggerimentoAttivo - 1);
      } else if (ev.key === 'Enter') {
        ev.preventDefault();
        if (suggerimentoAttivo >= 0 && voci[suggerimentoAttivo]) scegliTecnico(voci[suggerimentoAttivo].firstChild.textContent);
        else { chiudiSuggerimenti(); pianificaControllo(0); }
        return;
      } else if (ev.key === 'Escape') { chiudiSuggerimenti(); return; } else { return; }
      Array.prototype.forEach.call(voci, function (v, i) { v.setAttribute('aria-selected', i === suggerimentoAttivo ? 'true' : 'false'); });
    });
    $('tecnico').addEventListener('blur', function () {
      setTimeout(function () {
        chiudiSuggerimenti();
        if (stato.tecnico.trim() && !stato.risultato) pianificaControllo(0);
      }, 150);
    });

    $('categoria').addEventListener('change', function () { stato.categoria = this.value; pianificaControllo(0); });
    $('nonInElenco').addEventListener('click', registraNonInElenco);
    $('atleta').addEventListener('input', function () { stato.atleta = this.value; });
    $('delega').addEventListener('change', function () { stato.delega = this.checked; pianificaControllo(0); });
    $('registra').addEventListener('click', function () { registra(false); });
    $('registraAltro').addEventListener('click', function () { registra(true); });
    $('nota').addEventListener('input', function () { stato.nota = this.value; });
    $('cercaRegistro').addEventListener('input', mostraRegistro);
    $('filtroEsito').addEventListener('change', mostraRegistro);
    $('formModifica').addEventListener('submit', salvaModifica);
    $('chiudiGara').addEventListener('click', chiudiGara);
    $('rilMostra').addEventListener('click', function () { caricaRilevatori(false); });
    $('rilCopia').addEventListener('click', copiaCodice);
    $('rilCrea').addEventListener('click', function () {
      operaRilevatore('crea', null, { nome: $('rilNome').value.trim(), codiceNuovo: $('rilCodice').value.trim(), scade: $('rilScade').value });
    });
    $('impostazioni').addEventListener('close', chiudiPannelloRil);
    $('esportaCsv').addEventListener('click', esportaCsv);
    $('stampaPdf').addEventListener('click', stampaPdf);
    $('storicoGara').addEventListener('click', function () { mostraStorico(false); });
    $('storicoTutte').addEventListener('click', function () { mostraStorico(true); });
    $('storicoAgg').addEventListener('click', mostraStoricoAgg);
    $('codaInvia').addEventListener('click', function () { inviaCoda(); });
    $('codaSvuota').addEventListener('click', svuotaCoda);
    window.addEventListener('online', function () { inviaCoda(); });
    setInterval(function () { inviaCoda(); }, 30000);
    $('mAnnulla').addEventListener('click', chiudiModifica);

    Array.prototype.forEach.call(document.querySelectorAll('.schede button'), function (b) {
      b.addEventListener('click', function () { mostraScheda(b.dataset.tab); });
    });
    $('aggiornaRegistro').addEventListener('click', caricaRegistro);
    $('inviaMail').addEventListener('click', inviaMail);
    $('eliminaSelezionate').addEventListener('click', eliminaSelezionate);
    $('azzeraRegistro').addEventListener('click', azzeraRegistro);
    $('aggiornaDati').addEventListener('click', aggiornaDati);
  }

  caricaImpostazioni();
  collega();
  avviaControlloInattivita();
  desktop.addEventListener('change', applicaLayout);
  var codiceSalvato = memo('codice');
  if (codiceSalvato) {
    // accesso automatico: niente lampo della schermata di login mentre si verifica il codice
    $('accesso').hidden = true;
    $('verifica').hidden = false;
    entra(codiceSalvato).then(function () { $('verifica').hidden = true; });
  }
})();
