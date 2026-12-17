/* Controllo tecnici FISG - web-app. Dialoga con lo script Apps Script del foglio Google (vedi README). */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var stato = {
    codice: '', dati: null, gara: '', tecnico: '', disciplina: '', fascia: '', categoria: '',
    atleta: '', nota: '', delega: false, registro: [], ultima: null, risultato: null, nrControllo: 0, nrRegistro: 0, timer: null, occupato: false
  };

  /* ---------- utilità ---------- */

  /* ---------- impostazioni del dispositivo ---------- */

  var PREDEFINITE = {
    mantieni: { disciplina: true, fascia: true, categoria: true, atleta: false, delega: false, nota: false },
    testo: 'normale',
    nascondiGiorni: 30,   // 0 = mostra tutte le gare
    tipi: null            // null = tutti i tipi; altrimenti elenco dei tipi mostrati ('' = tipo non noto)
  };
  var DIMENSIONI = { normale: '100%', grande: '118%', enorme: '135%' };
  var impostazioni = JSON.parse(JSON.stringify(PREDEFINITE));

  function caricaImpostazioni() {
    try {
      var salvate = JSON.parse(memo('impostazioni') || '{}');
      if (salvate.mantieni) Object.keys(PREDEFINITE.mantieni).forEach(function (k) {
        if (typeof salvate.mantieni[k] === 'boolean') impostazioni.mantieni[k] = salvate.mantieni[k];
      });
      if (DIMENSIONI[salvate.testo]) impostazioni.testo = salvate.testo;
      if (typeof salvate.nascondiGiorni === 'number') impostazioni.nascondiGiorni = salvate.nascondiGiorni;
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
    var corpo = Object.assign({ azione: azione, codice: stato.codice }, extra || {});
    // Testo semplice: evita la richiesta preliminare CORS, che Apps Script non gestisce
    return fetch(window.CONFIG.API_URL, { method: 'POST', body: JSON.stringify(corpo) })
      .then(function (r) {
        if (!r.ok) throw new Error('Servizio non raggiungibile (' + r.status + ')');
        return r.json();
      })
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
      memo('codice', codice);
      stato.dati = r.dati;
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
    $('app').hidden = true;
    $('bannerDati').hidden = true;
    stato.registro = [];
    stato.ultima = null;
    $('esci').hidden = true;
    $('apriImpostazioni').hidden = true;
    $('accesso').hidden = false;
    $('codice').value = '';
  }

  /* ---------- interfaccia ---------- */

  function avvia() {
    $('apriImpostazioni').hidden = false;
    $('accesso').hidden = true;
    $('app').hidden = false;
    $('esci').hidden = false;

    riempiGare();
    segmenti('disciplina', stato.dati.discipline, 'disciplina');
    segmenti('fascia', stato.dati.fasce, 'fascia');
    riempiCategorie();
    $('rilevatore').value = memo('rilevatore');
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
    caricaRegistro();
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
      o.textContent = (p ? p + ' - ' : '') + g.nome;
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
    return stato.dati.gare.filter(function (g) { return g.nome === stato.gara; })[0] || null;
  }

  function mostraInfoGara() {
    var g = garaCorrente();
    $('garaInfo').textContent = g
      ? [periodo(g), g.tipo ? 'Tipo: ' + g.tipo : 'Tipo non noto', g.luogo].filter(Boolean).join(' · ')
      : '';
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

  function chiudiSuggerimenti() {
    $('suggerimenti').hidden = true;
    $('tecnico').setAttribute('aria-expanded', 'false');
  }

  function scegliTecnico(nome) {
    $('tecnico').value = nome;
    stato.tecnico = nome;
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
      mostraEsito(null, e.message);
    });
  }

  function abilitaRegistra(si) {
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

  function registra(altro) {
    var rilevatore = $('rilevatore').value.trim();
    if (!rilevatore) { avviso('Indica il nome del rilevatore.'); $('rilevatore').focus(); return; }
    memo('rilevatore', rilevatore);
    var bottone = altro ? $('registraAltro') : $('registra');
    var testoPrima = bottone.textContent;
    occupato(true, bottone, 'Registro…');
    $('registra').disabled = true; $('registraAltro').disabled = true;
    var p = parametriControllo();
    p.atleta = $('atleta').value.trim();
    p.nota = $('nota').value.trim();
    p.rilevatore = rilevatore;
    function fine() {
      occupato(false, bottone);
      bottone.textContent = testoPrima;
      abilitaRegistra(!!stato.risultato);
    }
    api('registra', p).then(function (r) {
      fine();
      if (!r.ok) { avviso(r.errore || 'Registrazione non riuscita.', 6000); return; }
      if (!r.registrato) {
        avviso('Già registrato il ' + r.quando + ' (stessa gara, tecnico e atleta): non aggiunto.', 7000);
        return;
      }
      var u = { gara: p.gara, riga: r.riga, chiave: r.chiave, p: p };
      stato.ultima = u;
      avviso('Registrato: ' + p.tecnico, 10000, 'Annulla', function () { annullaUltima(u); });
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
      caricaRegistro();
    }).catch(function (e) { fine(); avviso(e.message, 6000); });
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
      li.className = 'con-selezione ' + classeEsito(x);
      var spunta = document.createElement('input');
      spunta.type = 'checkbox';
      spunta.dataset.riga = x.riga;
      spunta.dataset.chiave = x.chiave;
      spunta.setAttribute('aria-label', 'Seleziona ' + x.tecnico);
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
      mostraRegistro();
      mostraNotaTecnico();
    }).catch(function (e) { if (n === stato.nrRegistro) avviso(e.message, 5000); });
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
      c.checked = !impostazioni.tipi || impostazioni.tipi.indexOf(t) >= 0;
      c.addEventListener('change', cambiaFiltroTipi);
      l.appendChild(c);
      l.appendChild(document.createTextNode(' ' + (t || 'Tipo non noto')));
      box.appendChild(l);
    });
  }

  function cambiaFiltroTipi() {
    var spunte = Array.prototype.slice.call($('filtroTipi').querySelectorAll('input'));
    var attivi = spunte.filter(function (c) { return c.checked; }).map(function (c) { return c.dataset.tipo; });
    impostazioni.tipi = attivi.length === spunte.length ? null : attivi;
    salvaImpostazioni();
    aggiornaElencoGare();
  }

  function aggiornaElencoGare() {
    var prima = stato.gara;
    riempiGare();
    aggiornaFascia();
    if (stato.gara !== prima) {
      memo('gara', stato.gara);
      pianificaControllo(0);
      caricaRegistro();
    }
  }

  function aggiornaSegmentoTesto() {
    Array.prototype.forEach.call($('dimensioneTesto').children, function (b) {
      b.setAttribute('aria-checked', b.dataset.testo === impostazioni.testo ? 'true' : 'false');
    });
  }

  function apriImpostazioni() {
    Array.prototype.forEach.call(document.querySelectorAll('[data-mantieni]'), function (c) {
      c.checked = !!impostazioni.mantieni[c.dataset.mantieni];
    });
    $('nascondiGare').value = String(impostazioni.nascondiGiorni);
    aggiornaSegmentoTesto();
    riempiFiltroTipi();
    var d = $('impostazioni');
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
  }

  function collegaImpostazioni() {
    $('apriImpostazioni').addEventListener('click', apriImpostazioni);
    $('salvaImpostazioni').addEventListener('click', function () {
      salvaImpostazioni();
      var d = $('impostazioni');
      if (d.close) d.close(); else d.removeAttribute('open');
      avviso('Modifiche salvate');
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-mantieni]'), function (c) {
      c.addEventListener('change', function () { impostazioni.mantieni[c.dataset.mantieni] = c.checked; salvaImpostazioni(); });
    });
    Array.prototype.forEach.call($('dimensioneTesto').children, function (b) {
      b.addEventListener('click', function () {
        impostazioni.testo = b.dataset.testo;
        salvaImpostazioni();
        applicaDimensioneTesto();
        aggiornaSegmentoTesto();
      });
    });
    $('nascondiGare').addEventListener('change', function () {
      impostazioni.nascondiGiorni = Number(this.value);
      salvaImpostazioni();
      aggiornaElencoGare();
    });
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
      caricaRegistro();
    });

    $('tecnico').addEventListener('input', function () {
      stato.tecnico = this.value;
      mostraNotaTecnico();
      mostraSuggerimenti();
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
    $('atleta').addEventListener('input', function () { stato.atleta = this.value; });
    $('delega').addEventListener('change', function () { stato.delega = this.checked; pianificaControllo(0); });
    $('registra').addEventListener('click', function () { registra(false); });
    $('registraAltro').addEventListener('click', function () { registra(true); });
    $('nota').addEventListener('input', function () { stato.nota = this.value; });
    $('cercaRegistro').addEventListener('input', mostraRegistro);
    $('filtroEsito').addEventListener('change', mostraRegistro);
    $('formModifica').addEventListener('submit', salvaModifica);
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
  desktop.addEventListener('change', applicaLayout);
  var codiceSalvato = memo('codice');
  if (codiceSalvato) {
    // accesso automatico: niente lampo della schermata di login mentre si verifica il codice
    $('accesso').hidden = true;
    $('verifica').hidden = false;
    entra(codiceSalvato).then(function () { $('verifica').hidden = true; });
  }
})();
