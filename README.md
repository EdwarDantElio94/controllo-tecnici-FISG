# Controllo tecnici FISG

Web-app per verificare, durante le gare di pattinaggio di figura, che ogni tecnico presente abbia la qualifica
necessaria per accompagnare gli atleti, e registrare le presenze.

- **Pagina web** (questa cartella): `index.html`, `style.css`, `app.js`, `config.js`. Pubblicabile con GitHub Pages.
- **Backend** (`apps-script/`): un foglio Google con Apps Script, che contiene elenco tecnici, calendario gare,
  regole e registro. La web-app lo interroga con un codice di accesso.

```
telefono ──► GitHub Pages (pagina) ──► Apps Script (web-app) ──► Foglio Google
                                              └──► FISG (tecnici e calendario, aggiornati ogni mese)
```

## Regole di qualifica

| Qualifica | Bronze | Silver | Gold | Elite |
|---|---|---|---|---|
| Maestro di Base | sì | solo con delega | no | no |
| 1° livello | sì | sì | sì | solo con delega |
| 2°, 3°, 4° livello | sì | sì | sì | sì |

Nelle gare Sociali e Intersociali la fascia non si sceglie (basta il Maestro di Base). La categoria è facoltativa.
Le regole si modificano nella scheda **Regole** del foglio. La delega è un'autocertificazione del tecnico:
l'esito è 🟡 e la verifica spetta alla Federazione.

## Installazione

### 1. Backend (foglio Google)

1. Apri il foglio e **Estensioni → Apps Script**. Nel progetto devono esserci i tre file di `apps-script/`:
   `Codice.gs`, `AggiornaFISG.gs`, `Api.gs`.
2. Ricarica il foglio. Dal menu **FISG** esegui, nell'ordine:
   1. *Configura web-app (codici ed email)*: crea i fogli di servizio, imposta il codice amministratore
      e l'email che riceve il registro. I codici restano nelle proprietà dello script, non nel codice.
   2. *Attiva aggiornamento automatico* e poi *Aggiorna dati ora* (la prima volta).
   3. *Blocca foglio (solo proprietario)*, se vuoi proteggere le schede.
3. In Apps Script: **Distribuisci → Nuova distribuzione → App web**, *Esegui come: Me*, *Chi ha accesso: Chiunque*.
   Copia l'URL che termina con `/exec`.
4. Dopo ogni modifica al codice: **Distribuisci → Gestisci distribuzioni → Modifica → Nuova versione**.

### 2. Pagina web

1. In `config.js` scrivi l'URL `/exec` nel campo `API_URL`.
2. Su GitHub: **Settings → Pages → Source: Deploy from a branch → `main` / root**.
3. L'indirizzo sarà `https://<utente>.github.io/controllo-tecnici-FISG/`.

## Funzioni del registro

- **Annulla**: dopo "Registra" compare per 10 secondi il pulsante Annulla (la voce viene eliminata e il modulo ricompilato).
- **+ altro atleta**: registra e lascia compilato il tecnico per un altro atleta.
- **Modifica** di una voce del registro e **Nota** libera (max 200 caratteri, compare anche nella mail).
- **Filtri** del registro per esito/delega e ricerca testuale; badge "già registrato" tra i suggerimenti del tecnico.
- Avviso giallo se l'elenco tecnici/gare è aggiornato da più di 35 giorni.

## Funzioni di gestione

- **Coda offline**: senza connessione le registrazioni restano sul dispositivo e partono da sole al ritorno della linea (la pagina deve essere già aperta).
- **Chiudi gara e invia**: manda la mail del registro e rende la gara di sola lettura, in modo definitivo (per riaprirla si cancella la riga nel foglio "Chiusure").
- **Esporta**: CSV (Excel) e stampa/PDF A4 del registro.
- **Storico**: foglio "Storico" e schermata per l'amministratore con chi ha fatto cosa e quando.
- **Codici per rilevatore**: foglio "Rilevatori" (Nome, Codice, Attivo SI/NO) nel foglio Google; non vanno mai scritti in questo repository.

## Impostazioni del dispositivo

Il pulsante **Impostazioni** (dopo l'accesso) permette di scegliere, per quel dispositivo: cosa resta compilato dopo una
registrazione (disciplina, fascia, categoria, atleta, delega), la dimensione del testo, e quali gare mostrare nel menu
(nascondere quelle concluse da più di N giorni, filtrare per tipo). Di base sono nascoste le gare concluse da più di 30 giorni.

## Sicurezza

- Il repository è pubblico: **non inserire mai codici, email o elenchi di tecnici** nei file. L'URL in `config.js`
  non è un segreto, perché ogni richiesta richiede il codice di accesso (i codici sbagliati vengono rallentati).
- Senza codice valido il backend non restituisce dati.
- Mail: il destinatario si può scrivere nella web-app (un solo indirizzo); l'indirizzo impostato nello script resta sempre in copia. Massimo 15 mail all'ora.
- Eliminazione: le singole voci si eliminano con il codice di accesso; l'azzeramento del registro di una gara richiede il codice amministratore. Le eliminazioni sono definitive.
- Si entra solo con i codici personali del foglio *Rilevatori* (Nome, Codice di almeno 6 caratteri, Attivo SI/NO): per aggiungere, cambiare o disattivare un codice si modifica il foglio. Il foglio ha anche la colonna *Scade il* (il codice vale fino a tutto quel giorno). Le operazioni sui rilevatori finiscono nel foglio *Storico rilevatori* (separato da *Storico*). Dalle Impostazioni dell'app, con il codice amministratore, si possono creare, disattivare, rigenerare ed eliminare i rilevatori e impostarne la scadenza; deve sempre restare almeno un codice attivo. Il codice amministratore si cambia da menu FISG → *Configura web-app*.

## Prova in locale

Con un qualsiasi server statico (`python3 -m http.server`) apri `http://localhost:8000`. Serve comunque l'URL del backend.


## Traccia degli aggiornamenti
Ogni aggiornamento di tecnici e gare confronta l'elenco con quello precedente e scrive le differenze (aggiunti, rimossi, modificati) nel foglio «Storico aggiornamenti»; sono consultabili anche in Impostazioni → Storico → «Aggiornamenti dati».


## Novità v18.15
- «Tecnico non in elenco»: registrazione come 🔴 con nota «non in albo».
- Contatori per esito in testa al registro e riepilogo all'inizio della mail.
- Riapertura di una gara chiusa (Impostazioni → Avanzate, codice amministratore).
- Disconnessione automatica per inattività (Impostazioni → Generale, predefinito 10 minuti).

- Le mail del registro (invio semplice e «Chiudi gara e invia») includono gli allegati CSV e PDF.

- v18.17: conferma «Già registrato. Registrare di nuovo?» sui doppioni; dopo ogni aggiornamento di tecnici e gare arriva una mail di riepilogo (totali e variazioni) all'indirizzo del registro.

## APK Android
La procedura «Crea APK» (scheda Actions del repository) genera `Tecnici-FISG.apk`, un involucro Android che apre la web-app online: gli aggiornamenti della pagina arrivano da soli, senza reinstallare. Per la firma servono i segreti `ANDROID_KEYSTORE_B64` e `ANDROID_KEYSTORE_PASSWORD` (mai nel repository).
