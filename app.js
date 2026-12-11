/* PRESENZE GAT – web app per la timbratura dello staff
 *
 * Funzionamento:
 *  1. Attivazione: il collaboratore apre il suo link personale (…/?codice=XXXXXXXX) oppure digita il codice.
 *     Il codice resta salvato sul telefono e lo identifica nelle timbrature.
 *  2. Timbratura: tocca Entrata o Uscita → l'app legge il QR all'ingresso e, nello stesso momento,
 *     la posizione del telefono (una volta sola) → invia tutto al server, che controlla e registra l'ora.
 */

const CHIAVE_CODICE = 'presenzeGat.codice';
const CHIAVE_INFORMATIVA = 'presenzeGat.informativaLetta';
const PREFISSO_QR = 'GATPRESENZE:';
const PRECISIONE_BUONA_M = 15;   // smette di aspettare il GPS appena la precisione è sotto questa soglia
const ATTESA_GPS_MAX_MS = 12000; // tempo massimo per leggere la posizione

const $ = (id) => document.getElementById(id);
let scanner = null;
let annullaScansione = null;

// ---------------------------------------------------------------------------
// Memoria del telefono (con protezione se il browser la blocca)
// ---------------------------------------------------------------------------
function leggiMemoria(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
function scriviMemoria(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* ignorato */ } }
function cancellaMemoria(k) { try { localStorage.removeItem(k); } catch (e) { /* ignorato */ } }

// ---------------------------------------------------------------------------
// Navigazione tra schermate
// ---------------------------------------------------------------------------
function mostra(id) {
  document.querySelectorAll('.schermata').forEach((s) => { s.hidden = s.id !== id; });
  window.scrollTo(0, 0);
}
function attesa(testo) { $('testo-attesa').textContent = testo; mostra('sch-attesa'); }
function esito(ok, testo) {
  $('box-esito').className = 'esito ' + (ok ? 'ok' : 'ko');
  $('icona-esito').textContent = ok ? '✓' : '!';
  $('testo-esito').textContent = testo;
  mostra('sch-esito');
}

const eIphone = () => /iPhone|iPad|iPod/.test(navigator.userAgent) ||
  (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const eInstallata = () => window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;

// ---------------------------------------------------------------------------
// Comunicazione con il server (Google Apps Script)
// Il corpo è inviato come testo semplice: così il browser non blocca la richiesta verso Google.
// ---------------------------------------------------------------------------
async function chiamaServer(azione, dati) {
  if (!CONFIG.urlServer || CONFIG.urlServer.indexOf('http') !== 0) {
    throw new Error('App non configurata: manca l\'indirizzo del server in config.js.');
  }
  const corpo = Object.assign({ azione: azione, codice: leggiMemoria(CHIAVE_CODICE) }, dati || {});
  let risposta;
  try {
    risposta = await fetch(CONFIG.urlServer, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(corpo)
    });
  } catch (e) {
    throw new Error('Connessione assente o instabile. Controlla la rete e riprova.');
  }
  if (!risposta.ok) throw new Error('Il server non risponde (errore ' + risposta.status + '). Riprova tra poco.');
  return risposta.json();
}

// ---------------------------------------------------------------------------
// Avvio
// ---------------------------------------------------------------------------
function avvio() {
  $('piede').textContent = CONFIG.societa;
  $('email-contatto').textContent = CONFIG.emailContatto;

  // Codice arrivato dal link personale
  const parametri = new URLSearchParams(location.search);
  const dalLink = (parametri.get('codice') || '').trim().toUpperCase();
  if (dalLink) scriviMemoria(CHIAVE_CODICE, dalLink);

  const codice = leggiMemoria(CHIAVE_CODICE);

  // Su iPhone l'app aggiunta alla Home ha una memoria separata da Safari:
  // al primo accesso da Safari spieghiamo come installarla e mostriamo il codice da reinserire.
  if (eIphone() && !eInstallata() && codice && !sessionStorage.getItem('usaSafari')) {
    $('codice-da-copiare').textContent = codice;
    mostra('sch-installa');
    return;
  }
  vaiAvanti();
}

function vaiAvanti() {
  if (!leggiMemoria(CHIAVE_CODICE)) { mostra('sch-attiva'); return; }
  if (!leggiMemoria(CHIAVE_INFORMATIVA)) { mostra('sch-informativa'); return; }
  caricaStato();
}

async function attiva() {
  const codice = $('campo-codice').value.trim().toUpperCase().replace(/\s/g, '');
  $('errore-attiva').hidden = true;
  if (codice.length !== 8) {
    $('errore-attiva').textContent = 'Il codice è di 8 caratteri.';
    $('errore-attiva').hidden = false;
    return;
  }
  // Verifica subito il codice con il server, così un errore di battitura si scopre qui
  scriviMemoria(CHIAVE_CODICE, codice);
  $('btn-attiva').disabled = true;
  try {
    const r = await chiamaServer('stato');
    if (!r.ok && r.codiceNonValido) { codiceRifiutato(r.messaggio); return; }
  } catch (e) {
    // senza rete non si può verificare: si prosegue, il controllo avverrà alla prima timbratura
  } finally {
    $('btn-attiva').disabled = false;
  }
  vaiAvanti();
}

// ---------------------------------------------------------------------------
// Stato: chi sono e se ho un'entrata aperta
// ---------------------------------------------------------------------------
async function caricaStato() {
  mostra('sch-principale');
  $('stato').textContent = 'Caricamento…';
  $('stato').className = 'stato';
  try {
    const r = await chiamaServer('stato');
    if (!r.ok) {
      if (r.codiceNonValido) return codiceRifiutato(r.messaggio);
      $('stato').textContent = r.messaggio;
      return;
    }
    $('saluto').textContent = 'Ciao, ' + nomeProprio(r.nome) + '!';
    attivitaDisponibili = r.attivita || [];
    mostraStato(r.presenzaAperta);
  } catch (e) {
    $('stato').textContent = e.message;
  }
}

// Attività che la persona può scegliere all'entrata ([{codice, nome}]), ricevute dal server
let attivitaDisponibili = [];

function mostraStato(presenza) {
  if (presenza) {
    $('stato').textContent = 'Sei entrata/o alle ' + presenza.entrata + (presenza.sede ? ' – ' + presenza.sede : '')
      + (presenza.attivita && attivitaDisponibili.length > 1 ? ' (' + presenza.attivita + ')' : '') + '. A fine lezione tocca Uscita.';
    $('stato').className = 'stato dentro';
  } else {
    $('stato').textContent = 'Nessuna entrata aperta. All\'arrivo in palestra tocca Entrata.';
    $('stato').className = 'stato';
  }
}

// "ROSSI MARIA" / "Rossi Maria" → "Maria" (il cognome è scritto per primo)
function nomeProprio(cognomeNome) {
  const parti = String(cognomeNome || '').trim().split(/\s+/);
  const nome = parti.length > 1 ? parti.slice(1).join(' ') : parti[0] || '';
  return nome.toLowerCase().replace(/(^|\s|')\S/g, (c) => c.toUpperCase());
}

function codiceRifiutato(messaggio) {
  cancellaMemoria(CHIAVE_CODICE);
  $('errore-attiva').textContent = messaggio || 'Codice non valido.';
  $('errore-attiva').hidden = false;
  $('campo-codice').value = '';
  mostra('sch-attiva');
}

// ---------------------------------------------------------------------------
// Timbratura
// ---------------------------------------------------------------------------
async function timbra(tipo) {
  // Chi allena più attività sceglie, prima di inquadrare il QR, quella che sta per allenare
  let attivita = '';
  if (tipo === 'ENTRATA' && attivitaDisponibili.length > 1) {
    attivita = await scegliAttivita();
    if (!attivita) { caricaStato(); return; } // annullato
  }

  $('titolo-scanner').textContent = (tipo === 'ENTRATA' ? 'Entrata' : 'Uscita') + ': inquadra il QR all\'ingresso';
  $('nota-scanner').textContent = 'Tieni il telefono fermo a 20-30 cm dal QR.';
  $('nota-gps').textContent = 'Posizione: in lettura…';
  mostra('sch-scanner');

  // La posizione si legge mentre la persona inquadra il QR, per non far perdere tempo
  const posizione = leggiPosizione((p) => {
    $('nota-gps').textContent = 'Posizione: precisione ' + Math.round(p.precisione) + ' m';
  });

  let qr;
  try {
    qr = await leggiQr();
  } catch (e) {
    esito(false, e.message);
    return;
  }
  if (qr === null) { caricaStato(); return; } // annullato

  attesa('Verifico la posizione…');
  const pos = await posizione;
  if (pos.errore) { esito(false, pos.errore); return; }

  attesa('Registro la timbratura…');
  try {
    const r = await chiamaServer('timbra', { tipo: tipo, attivita: attivita, qr: qr, lat: pos.lat, lon: pos.lon, precisione: pos.precisione });
    if (r.codiceNonValido) return codiceRifiutato(r.messaggio);
    esito(r.ok, r.messaggio);
    if (navigator.vibrate) navigator.vibrate(r.ok ? 80 : [80, 60, 80]);
  } catch (e) {
    esito(false, e.message + ' La timbratura NON è stata registrata.');
  }
}

/** Mostra un pulsante per ogni attività e restituisce il codice scelto ('' se annullato). */
function scegliAttivita() {
  return new Promise((risolvi) => {
    const box = $('scelte-attivita');
    box.innerHTML = '';
    attivitaDisponibili.forEach((a) => {
      const b = elemento('button', 'scelta-attivita', a.nome);
      b.addEventListener('click', () => risolvi(a.codice));
      box.appendChild(b);
    });
    $('btn-annulla-attivita').onclick = () => risolvi('');
    mostra('sch-attivita');
  });
}

/**
 * Legge la posizione per qualche secondo e tiene la lettura più precisa.
 * Si ferma appena la precisione è buona (≤ 15 m) o dopo 12 secondi.
 */
function leggiPosizione(aggiornamento) {
  return new Promise((risolvi) => {
    if (!('geolocation' in navigator)) {
      risolvi({ errore: 'Questo telefono non fornisce la posizione al browser.' });
      return;
    }
    let migliore = null;
    let finito = false;
    const fine = (valore) => {
      if (finito) return;
      finito = true;
      navigator.geolocation.clearWatch(osservatore);
      clearTimeout(timer);
      risolvi(valore);
    };
    const osservatore = navigator.geolocation.watchPosition(
      (p) => {
        const lettura = { lat: p.coords.latitude, lon: p.coords.longitude, precisione: p.coords.accuracy };
        if (!migliore || lettura.precisione < migliore.precisione) migliore = lettura;
        if (aggiornamento) aggiornamento(migliore);
        if (migliore.precisione <= PRECISIONE_BUONA_M) fine(migliore);
      },
      (err) => {
        if (err.code === 1) {
          fine({ errore: eIphone()
            ? 'Posizione non autorizzata. Vai in Impostazioni → Privacy e sicurezza → Localizzazione: attivala e consenti l\'accesso a Safari (o all\'app), poi riprova.'
            : 'Posizione non autorizzata. Tocca il lucchetto accanto all\'indirizzo (o le impostazioni dell\'app), consenti la posizione e riprova.' });
        } else if (!migliore && err.code !== 3) {
          fine({ errore: 'Impossibile leggere la posizione. Controlla che la localizzazione del telefono sia attiva e riprova.' });
        }
      },
      { enableHighAccuracy: true, maximumAge: 0, timeout: ATTESA_GPS_MAX_MS }
    );
    const timer = setTimeout(() => {
      fine(migliore || { errore: 'Il telefono non ha trovato la posizione in tempo. Esci all\'aperto vicino all\'ingresso o riprova.' });
    }, ATTESA_GPS_MAX_MS);
  });
}

/**
 * Accende la fotocamera posteriore e restituisce il testo del primo QR delle presenze letto.
 * Restituisce null se la persona tocca Annulla.
 */
function leggiQr() {
  return new Promise(async (risolvi, rifiuta) => {
    let concluso = false;
    const chiudi = async () => {
      try { if (scanner && scanner.isScanning) await scanner.stop(); } catch (e) { /* ignorato */ }
      try { if (scanner) scanner.clear(); } catch (e) { /* ignorato */ }
      scanner = null;
    };
    annullaScansione = async () => {
      if (concluso) return;
      concluso = true;
      await chiudi();
      risolvi(null);
    };
    try {
      scanner = new Html5Qrcode('lettore', { verbose: false });
      await scanner.start(
        { facingMode: 'environment' },
        { fps: 10, qrbox: (l, a) => { const lato = Math.floor(Math.min(l, a) * 0.7); return { width: lato, height: lato }; } },
        async (testo) => {
          if (concluso) return;
          if (testo.indexOf(PREFISSO_QR) !== 0) {
            $('nota-scanner').textContent = 'Questo non è il QR delle presenze: inquadra quello affisso all\'ingresso.';
            return;
          }
          concluso = true;
          await chiudi();
          risolvi(testo);
        },
        () => { /* nessun QR nell'inquadratura: si continua a cercare */ }
      );
    } catch (e) {
      concluso = true;
      await chiudi();
      rifiuta(new Error(eIphone()
        ? 'Fotocamera non disponibile. Vai in Impostazioni → Safari → Fotocamera e scegli "Consenti", poi riprova.'
        : 'Fotocamera non disponibile. Consenti l\'uso della fotocamera a questa app dalle impostazioni del browser, poi riprova.'));
    }
  });
}

// ---------------------------------------------------------------------------
// Le mie ore: presenze e totale del mese in corso e del mese precedente
// ---------------------------------------------------------------------------
let datiOre = null;

async function mostraOre() {
  attesa('Carico le tue ore…');
  try {
    const r = await chiamaServer('ore');
    if (r.codiceNonValido) return codiceRifiutato(r.messaggio);
    if (!r.ok) { esito(false, r.messaggio); return; }
    datiOre = r.mesi;
    mostra('sch-ore');
    scegliMese(0);
  } catch (e) {
    esito(false, e.message);
  }
}

// Scrive un testo dentro un elemento nuovo (mai HTML, per sicurezza)
function elemento(tag, classe, testo) {
  const el = document.createElement(tag);
  if (classe) el.className = classe;
  if (testo !== undefined) el.textContent = testo;
  return el;
}

function scegliMese(i) {
  const m = datiOre[i];
  $('btn-mese-0').classList.toggle('attiva', i === 0);
  $('btn-mese-1').classList.toggle('attiva', i === 1);
  $('btn-mese-0').textContent = 'Mese in corso';
  $('btn-mese-1').textContent = datiOre[1].titolo.replace(/^\w/, (c) => c.toUpperCase());

  const totale = $('totale-ore');
  totale.innerHTML = '';
  totale.appendChild(elemento('div', 'etichetta', 'Ore del mese – ' + m.titolo));
  totale.appendChild(elemento('div', 'numero', m.totale));
  const perAttivita = m.perAttivita || [];
  const dividere = attivitaDisponibili.length > 1 || perAttivita.length > 1
    || perAttivita.some((a) => a.nome === 'Da assegnare');
  if (!dividere || !perAttivita.length) {
    totale.appendChild(elemento('div', 'etichetta', fraseExcel(m.totaleDecimale)));
  } else {
    // Più attività: ogni attività ha il suo numero da riportare nella sua colonna dell'Excel
    perAttivita.forEach((a) => {
      const riga = elemento('div', 'riga-attivita');
      riga.appendChild(elemento('div', 'nome-attivita', a.nome));
      riga.appendChild(elemento('div', 'numero-attivita', a.totale));
      riga.appendChild(elemento('div', 'etichetta', a.nome === 'Da assegnare'
        ? 'presenze senza attività: la segreteria la indicherà a breve'
        : fraseExcel(a.totaleDecimale)));
      totale.appendChild(riga);
    });
  }

  const avviso = $('avviso-mancanti');
  if (m.mancanti > 0) {
    avviso.textContent = m.mancanti === 1
      ? '1 presenza senza uscita: non è conteggiata. Avvisa la segreteria per completarla.'
      : m.mancanti + ' presenze senza uscita: non sono conteggiate. Avvisa la segreteria per completarle.';
    avviso.hidden = false;
  } else {
    avviso.hidden = true;
  }

  const lista = $('elenco-presenze');
  lista.innerHTML = '';
  if (!m.presenze.length) {
    lista.appendChild(elemento('li', 'vuoto', 'Nessuna presenza registrata in questo mese.'));
    return;
  }
  m.presenze.forEach((t) => {
    const li = document.createElement('li');
    const sinistra = document.createElement('div');
    sinistra.appendChild(elemento('div', 'quando', t.giorno));
    sinistra.appendChild(elemento('div', 'dettaglio',
      t.sede + (attivitaDisponibili.length > 1 && t.attivita ? ' · ' + t.attivita : '') + ' · ' + t.entrata + (t.uscita ? '–' + t.uscita : '') + (t.manuale ? ' · inserito dalla segreteria' : '')));
    li.appendChild(sinistra);
    li.appendChild(t.mancante ? elemento('div', 'mancante', 'Uscita mancante') : elemento('div', 'durata', t.ore));
    lista.appendChild(li);
  });
}

function fraseExcel(oreDecimali) {
  return 'pari a ' + Number(oreDecimali).toFixed(2).replace('.', ',') + ' da inserire nell\'excel delle ore mensili';
}

// ---------------------------------------------------------------------------
// Pulsanti
// ---------------------------------------------------------------------------
document.addEventListener('DOMContentLoaded', () => {
  $('btn-attiva').addEventListener('click', attiva);
  $('campo-codice').addEventListener('keydown', (e) => { if (e.key === 'Enter') attiva(); });
  $('btn-informativa').addEventListener('click', () => { scriviMemoria(CHIAVE_INFORMATIVA, new Date().toISOString()); vaiAvanti(); });
  $('btn-usa-safari').addEventListener('click', () => { sessionStorage.setItem('usaSafari', '1'); vaiAvanti(); });
  $('btn-entrata').addEventListener('click', () => timbra('ENTRATA'));
  $('btn-uscita').addEventListener('click', () => timbra('USCITA'));
  $('btn-aggiorna').addEventListener('click', caricaStato);
  $('btn-mie-ore').addEventListener('click', mostraOre);
  $('btn-mese-0').addEventListener('click', () => scegliMese(0));
  $('btn-mese-1').addEventListener('click', () => scegliMese(1));
  $('btn-indietro').addEventListener('click', caricaStato);
  $('btn-annulla').addEventListener('click', () => { if (annullaScansione) annullaScansione(); });
  $('btn-ok').addEventListener('click', caricaStato);

  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  avvio();
});
