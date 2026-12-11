/**
 * PRESENZE GAT v1.4 – server (Google Apps Script)
 * Ginnastica Artistica Treviolo SSD a r.l.
 *
 * Questo script vive dentro il Foglio Google "Presenze GAT".
 * - Riceve dalla web app le timbrature di entrata e uscita.
 * - Controlla il QR code della sede e la distanza del telefono dall'ingresso.
 * - Registra l'ora ufficiale (quella del server, non del telefono).
 * - Abbina entrata e uscita in una presenza e ne calcola la durata.
 * - Prepara il riepilogo mensile delle ore e lo invia in Excel.
 *
 * Schede del Foglio "Presenze GAT" (solo contabilità, da non condividere):
 *   Collaboratori  – chi può timbrare e il suo codice di attivazione
 *   Sedi           – palestre, coordinate dell'ingresso, raggio ammesso, QR
 *   Timbrature     – registro di ogni tentativo, anche rifiutato
 *   Impostazioni   – parametri modificabili senza toccare il codice
 *   Attivita       – attività allenate (Artistica, Acrobatica, Fitness…): una riga per attività
 *
 * File separato "Registro Presenze" (condiviso con la segreteria):
 *   Entrate e uscite – una riga per presenza: entrata + uscita abbinate, con la durata.
 *                      È l'unico posto in cui la segreteria corregge e aggiunge le presenze.
 */

// ---------------------------------------------------------------------------
// Costanti
// ---------------------------------------------------------------------------

const FOGLIO_COLLABORATORI = 'Collaboratori';
const FOGLIO_SEDI = 'Sedi';
const FOGLIO_TIMBRATURE = 'Timbrature';
const FOGLIO_PRESENZE = 'Entrate e uscite';     // scheda del file Registro Presenze
const NOME_FILE_REGISTRO = 'Registro Presenze';
const FOGLIO_VECCHIO_V13 = 'Turni';              // nome usato fino alla v1.3, serve solo a spostarne i dati
const FOGLIO_IMPOSTAZIONI = 'Impostazioni';
const FOGLIO_ATTIVITA = 'Attivita';

const INTESTAZIONI = {
  Collaboratori: ['id_collaboratore', 'cognome_nome', 'codice_attivazione', 'attivo', 'link_attivazione', 'attivita'],
  Sedi: ['codice_sede', 'nome_sede', 'lat', 'lon', 'raggio_m', 'distanza_max_m', 'segreto_qr', 'contenuto_qr'],
  Timbrature: ['data_ora', 'id_collaboratore', 'cognome_nome', 'codice_sede', 'tipo', 'distanza_m', 'precisione_m', 'esito', 'manuale', 'nota', 'attivita'],
  'Entrate e uscite': ['id_collaboratore', 'cognome_nome', 'codice_sede', 'entrata', 'uscita', 'durata_ore', 'stato', 'manuale', 'nota', 'ore_conteggiate', 'attivita'],
  Impostazioni: ['chiave', 'valore', 'descrizione'],
  Attivita: ['codice_attivita', 'nome_attivita', 'attiva']
};

// Attività iniziali: per aggiungerne una nuova basta una riga nel foglio Attivita
const ATTIVITA_INIZIALI = [
  ['ARTISTICA', 'Artistica', 'SÌ'],
  ['ACROBATICA', 'Acrobatica', 'SÌ'],
  ['FITNESS', 'Fitness', 'SÌ']
];

const IMPOSTAZIONI_INIZIALI = [
  ['url_webapp', '', 'Indirizzo della web app su GitHub Pages, es. https://nomeutente.github.io/presenze-gat/'],
  ['email_riepilogo', 'contabilita.ginnasticatreviolo@gmail.com', 'Caselle che ricevono l\'Excel mensile, separate da virgola (contabilità e segreteria)'],
  ['ore_max_presenza', 12, 'Dopo quante ore un\'entrata senza uscita viene chiusa come USCITA MANCANTE'],
  ['id_registro_presenze', '', 'Identificativo del file Registro Presenze: lo compila lo script, non modificarlo'],
  ['raggio_default_m', 100, 'Raggio ammesso proposto per una nuova sede, in metri'],
  ['distanza_max_default_m', 100, 'Distanza massima assoluta proposta per una nuova sede, in metri']
];

const PREFISSO_QR = 'GATPRESENZE';
const ALFABETO_CODICI = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // senza 0/O, 1/I/L per evitare confusioni
const FORMATO_DATA_ORA = 'dd/MM/yyyy HH:mm';

const STATO_APERTO = 'APERTO';
const STATO_CHIUSO = 'CHIUSO';
const STATO_USCITA_MANCANTE = 'USCITA MANCANTE';

// ---------------------------------------------------------------------------
// Menu del Foglio
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Presenze')
    .addItem('1. Configura i fogli (prima volta)', 'configuraFogli')
    .addItem('2. Genera codici e link dei collaboratori', 'generaCodiciCollaboratori')
    .addItem('3. Genera i codici dei QR delle sedi', 'generaCodiciQr')
    .addSeparator()
    .addItem('Riepilogo di un mese…', 'riepilogoMeseDaMenu')
    .addItem('Invia per email il riepilogo di un mese…', 'inviaRiepilogoDaMenu')
    .addItem('Chiudi le entrate rimaste aperte troppo a lungo', 'chiudiEntrateScadute')
    .addItem('Aggiorna gli elenchi del Registro Presenze', 'aggiornaElenchiRegistro')
    .addSeparator()
    .addItem('Attiva l\'invio automatico a fine mese', 'attivaInvioAutomatico')
    .addItem('Proteggi i fogli tecnici', 'proteggiFogli')
    .addToUi();
}

// ---------------------------------------------------------------------------
// Ruoli: contabilità (gestione tecnica) e segreteria (correzione delle presenze)
// ---------------------------------------------------------------------------

/**
 * Protegge Collaboratori, Sedi, Timbrature, Impostazioni e Attivita: solo il proprietario del Foglio
 * (la contabilità) può modificarli. Il Foglio "Presenze GAT" non va condiviso con la segreteria,
 * che lavora solo nel file separato Registro Presenze.
 * Il registro Timbrature resta così una traccia non modificabile di ciò che è arrivato dai telefoni.
 */
function proteggiFogli() {
  const ss = SpreadsheetApp.getActive();
  const io = Session.getEffectiveUser();
  [FOGLIO_COLLABORATORI, FOGLIO_SEDI, FOGLIO_TIMBRATURE, FOGLIO_IMPOSTAZIONI, FOGLIO_ATTIVITA].forEach(function (nome) {
    const foglio = ss.getSheetByName(nome);
    if (!foglio) return;
    foglio.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
    const protezione = foglio.protect().setDescription('Gestione tecnica: solo contabilità');
    protezione.addEditor(io);
    protezione.removeEditors(protezione.getEditors().filter(function (u) { return u.getEmail() !== io.getEmail(); }));
    if (protezione.canDomainEdit()) protezione.setDomainEdit(false);
  });
  SpreadsheetApp.getUi().alert('Protezione attiva sui fogli tecnici. La segreteria lavora solo nel file Registro Presenze.');
}

/**
 * Correzioni della segreteria nella scheda "Entrate e uscite" del file Registro Presenze.
 * Si attiva da sola a ogni modifica fatta a mano (attivatore installato da configuraFogli).
 *  - Scelto il cognome e nome, compila l'identificativo (e viceversa).
 *  - Modificate entrata o uscita: segna la riga come inserita a mano (manuale = SÌ),
 *    ricalcola la durata e, se ci sono entrambe, mette lo stato CHIUSO.
 *  - Uscita uguale o precedente all'entrata: durata vuota e nota di avviso.
 * Le scritture fatte dallo script per le timbrature dal telefono non attivano questa funzione.
 */
function quandoModificato(e) {
  if (!e || !e.range) return;
  const foglio = e.range.getSheet();
  if (foglio.getName() !== FOGLIO_PRESENZE) return;
  const intestazioni = INTESTAZIONI[FOGLIO_PRESENZE];
  const col = function (campo) { return intestazioni.indexOf(campo) + 1; };
  const primaRiga = Math.max(e.range.getRow(), 2);
  const ultimaRiga = e.range.getLastRow();
  const primaCol = e.range.getColumn();
  const ultimaCol = e.range.getLastColumn();
  const tocca = function (campo) { return col(campo) >= primaCol && col(campo) <= ultimaCol; };
  if (ultimaRiga < 2) return;

  const collaboratori = leggiFoglio_(FOGLIO_COLLABORATORI);
  for (let r = primaRiga; r <= ultimaRiga; r++) {
    const valori = foglio.getRange(r, 1, 1, intestazioni.length).getValues()[0];
    const riga = {};
    intestazioni.forEach(function (h, j) { riga[h] = valori[j]; });
    const modifiche = {};

    if (tocca('cognome_nome') && riga.cognome_nome) {
      const c = collaboratori.filter(function (x) { return x.cognome_nome === riga.cognome_nome; })[0];
      if (c) {
        modifiche.id_collaboratore = c.id_collaboratore;
        const sue = attivitaDi_(c);
        if (!riga.attivita && sue.length === 1) modifiche.attivita = sue[0].codice;
      }
    } else if (tocca('id_collaboratore') && riga.id_collaboratore) {
      const c = collaboratori.filter(function (x) { return x.id_collaboratore === riga.id_collaboratore; })[0];
      if (c) modifiche.cognome_nome = c.cognome_nome;
    }

    if (tocca('entrata') || tocca('uscita')) {
      modifiche.manuale = 'SÌ';
      if (riga.entrata instanceof Date && riga.uscita instanceof Date) {
        if (riga.uscita.getTime() > riga.entrata.getTime()) {
          modifiche.durata_ore = arrotonda2_((riga.uscita.getTime() - riga.entrata.getTime()) / 3600000);
          modifiche.ore_conteggiate = arrotondaQuarto_(modifiche.durata_ore);
          modifiche.stato = STATO_CHIUSO;
          if (!riga.nota || String(riga.nota).indexOf('ATTENZIONE') === 0 || String(riga.nota).indexOf('Chiuso in automatico') === 0) {
            modifiche.nota = 'Correzione segreteria';
          }
        } else {
          modifiche.durata_ore = '';
          modifiche.ore_conteggiate = '';
          modifiche.nota = 'ATTENZIONE: uscita uguale o precedente all\'entrata';
        }
      } else if (riga.entrata instanceof Date && !riga.uscita) {
        modifiche.durata_ore = '';
        modifiche.ore_conteggiate = '';
        if (!riga.stato) modifiche.stato = STATO_USCITA_MANCANTE;
      }
    }

    Object.keys(modifiche).forEach(function (campo) {
      foglio.getRange(r, col(campo)).setValue(modifiche[campo]);
    });
  }
}

// ---------------------------------------------------------------------------
// Ricezione delle richieste dalla web app
// ---------------------------------------------------------------------------

function doGet() {
  return risposta_({ ok: true, servizio: 'Presenze GAT', ora: formattaDataOra_(new Date()) });
}

function doPost(e) {
  let esito;
  try {
    const richiesta = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (richiesta.azione === 'stato') {
      esito = azioneStato_(richiesta);
    } else if (richiesta.azione === 'timbra') {
      esito = azioneTimbra_(richiesta);
    } else if (richiesta.azione === 'ore') {
      esito = azioneOre_(richiesta);
    } else {
      esito = { ok: false, messaggio: 'Richiesta non riconosciuta.' };
    }
  } catch (err) {
    esito = { ok: false, messaggio: 'Errore del server: ' + err.message };
  }
  return risposta_(esito);
}

function risposta_(oggetto) {
  return ContentService.createTextOutput(JSON.stringify(oggetto))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Azione "stato": riconosce il collaboratore dal codice e dice
 * se ha un'entrata aperta (cioè se risulta in palestra).
 */
function azioneStato_(richiesta) {
  const collaboratore = trovaCollaboratore_(richiesta.codice);
  if (!collaboratore) {
    return { ok: false, codiceNonValido: true, messaggio: 'Codice di attivazione non valido o disattivato.' };
  }
  chiudiEntrateScadutePer_(collaboratore.id_collaboratore);
  const aperto = trovaPresenzaAperta_(collaboratore.id_collaboratore);
  return {
    ok: true,
    nome: collaboratore.cognome_nome,
    attivita: attivitaDi_(collaboratore),
    presenzaAperta: aperto ? descriviPresenza_(aperto) : null
  };
}

/**
 * Azione "timbra": registra un'entrata o un'uscita.
 * Passaggi:
 *  1. riconosce il collaboratore dal codice di attivazione;
 *  2. riconosce la sede dal QR (codice sede + codice segreto);
 *  3. controlla la distanza del telefono dall'ingresso;
 *  4. ENTRATA: controlla l'attività scelta e apre una presenza; USCITA: chiude la presenza aperta e ne calcola la durata;
 *  5. scrive la riga nel registro Timbrature, anche quando la timbratura è rifiutata.
 */
function azioneTimbra_(richiesta) {
  const blocco = LockService.getScriptLock();
  blocco.waitLock(20000);
  try {
    const adesso = new Date();
    const tipo = String(richiesta.tipo || '').toUpperCase();
    const riga = {
      data_ora: adesso, id_collaboratore: '', cognome_nome: '', codice_sede: '',
      tipo: tipo, distanza_m: '', precisione_m: '', esito: '', manuale: 'NO', nota: '', attivita: ''
    };

    // 1. Collaboratore
    const collaboratore = trovaCollaboratore_(richiesta.codice);
    if (!collaboratore) {
      return { ok: false, codiceNonValido: true, messaggio: 'Codice di attivazione non valido o disattivato. Chiedi un nuovo link alla segreteria.' };
    }
    riga.id_collaboratore = collaboratore.id_collaboratore;
    riga.cognome_nome = collaboratore.cognome_nome;

    if (tipo !== 'ENTRATA' && tipo !== 'USCITA') {
      return rifiuta_(riga, 'TIPO NON VALIDO', 'Tipo di timbratura non valido.');
    }

    // 2. Sede dal QR
    const sede = trovaSedeDaQr_(richiesta.qr);
    if (!sede) {
      return rifiuta_(riga, 'QR NON VALIDO', 'Il QR inquadrato non è un QR valido delle presenze. Inquadra quello affisso all\'ingresso.');
    }
    riga.codice_sede = sede.codice_sede;

    // 3. Posizione
    const lat = Number(richiesta.lat);
    const lon = Number(richiesta.lon);
    if (!isFinite(lat) || !isFinite(lon) || richiesta.lat === null || richiesta.lon === null) {
      return rifiuta_(riga, 'POSIZIONE NON DISPONIBILE', 'Il telefono non ha fornito la posizione. Attiva la localizzazione e riprova.');
    }
    const precisione = Math.min(Math.max(Number(richiesta.precisione) || 0, 0), 1000);
    const distanza = distanzaMetri_(lat, lon, Number(sede.lat), Number(sede.lon));
    riga.distanza_m = Math.round(distanza);
    riga.precisione_m = Math.round(precisione);
    const controllo = verificaDistanza_(distanza, precisione, Number(sede.raggio_m), Number(sede.distanza_max_m));
    if (!controllo.valida) {
      return rifiuta_(riga, 'TROPPO LONTANO',
        'Risulti a circa ' + Math.round(distanza) + ' metri dall\'ingresso di ' + sede.nome_sede +
        ' (precisione del GPS: ' + Math.round(precisione) + ' m). Avvicinati all\'ingresso, aspetta qualche secondo e riprova.');
    }

    // 4. Presenza
    chiudiEntrateScadutePer_(collaboratore.id_collaboratore);
    const aperto = trovaPresenzaAperta_(collaboratore.id_collaboratore);
    const ora = formattaOra_(adesso);

    if (tipo === 'ENTRATA') {
      if (aperto) {
        return rifiuta_(riga, 'ENTRATA GIÀ APERTA',
          'Hai già un\'entrata aperta dalle ' + formattaOra_(aperto.entrata) + ' (' + nomeSede_(aperto.codice_sede) + '). Registra prima l\'uscita.');
      }
      // Attività: chi ne ha una sola la riceve in automatico, chi ne ha più di una deve sceglierla
      const disponibili = attivitaDi_(collaboratore);
      let codiceAttivita = String(richiesta.attivita || '').trim().toUpperCase();
      if (disponibili.length === 1) codiceAttivita = disponibili[0].codice;
      const scelta = disponibili.filter(function (a) { return a.codice === codiceAttivita; })[0];
      if (!scelta) {
        return rifiuta_(riga, 'ATTIVITÀ NON SCELTA', 'Scegli l\'attività che stai per allenare e riprova.');
      }
      riga.attivita = scelta.codice;
      aggiungiRiga_(FOGLIO_PRESENZE, {
        id_collaboratore: collaboratore.id_collaboratore,
        cognome_nome: collaboratore.cognome_nome,
        codice_sede: sede.codice_sede,
        entrata: adesso, uscita: '', durata_ore: '', stato: STATO_APERTO, manuale: 'NO', nota: '', attivita: scelta.codice
      });
      riga.esito = 'OK';
      aggiungiRiga_(FOGLIO_TIMBRATURE, riga);
      return {
        ok: true, tipo: 'ENTRATA',
        messaggio: 'Entrata registrata alle ' + ora + ' – ' + sede.nome_sede + ' (' + scelta.nome + ')',
        presenzaAperta: { sede: sede.nome_sede, entrata: ora, attivita: scelta.nome }
      };
    }

    // USCITA
    if (!aperto) {
      return rifiuta_(riga, 'NESSUNA ENTRATA APERTA',
        'Non risulta un\'entrata aperta. Se hai dimenticato di timbrare l\'entrata, avvisa la segreteria.');
    }
    riga.attivita = aperto.attivita || '';
    const durataOre = arrotonda2_((adesso.getTime() - aperto.entrata.getTime()) / 3600000);
    const oreConteggiate = arrotondaQuarto_(durataOre);
    aggiornaRiga_(FOGLIO_PRESENZE, aperto._riga, { uscita: adesso, durata_ore: durataOre, ore_conteggiate: oreConteggiate, stato: STATO_CHIUSO });
    riga.esito = 'OK';
    aggiungiRiga_(FOGLIO_TIMBRATURE, riga);
    return {
      ok: true, tipo: 'USCITA',
      messaggio: 'Uscita registrata alle ' + ora + ' – ' + sede.nome_sede + '.',
      presenzaAperta: null
    };
  } finally {
    blocco.releaseLock();
  }
}

/**
 * Azione "ore" (pagina "Le mie ore" dell'app): le presenze e il totale delle ore conteggiate
 * del collaboratore nel mese in corso e nel mese precedente. Ognuno vede solo le proprie presenze.
 */
function azioneOre_(richiesta) {
  const collaboratore = trovaCollaboratore_(richiesta.codice);
  if (!collaboratore) {
    return { ok: false, codiceNonValido: true, messaggio: 'Codice di attivazione non valido o disattivato.' };
  }
  chiudiEntrateScadutePer_(collaboratore.id_collaboratore);
  const oggi = new Date();
  const anno = Number(Utilities.formatDate(oggi, fuso_(), 'yyyy'));
  const mese = Number(Utilities.formatDate(oggi, fuso_(), 'M'));
  const annoPrec = mese === 1 ? anno - 1 : anno;
  const mesePrec = mese === 1 ? 12 : mese - 1;
  const presenze = leggiFoglio_(FOGLIO_PRESENZE).filter(function (t) {
    return t.id_collaboratore === collaboratore.id_collaboratore && t.entrata instanceof Date;
  });
  return {
    ok: true,
    nome: collaboratore.cognome_nome,
    mesi: [oreMese_(presenze, anno, mese), oreMese_(presenze, annoPrec, mesePrec)]
  };
}

/** Presenze di un mese (in base alla data di entrata) con il totale delle ore conteggiate. */
function oreMese_(presenze, anno, mese) {
  const nomiMesi = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto',
    'settembre', 'ottobre', 'novembre', 'dicembre'];
  const giorni = ['dom', 'lun', 'mar', 'mer', 'gio', 'ven', 'sab'];
  const chiave = anno + '-' + ('0' + mese).slice(-2);
  let totale = 0;
  let mancanti = 0;
  const elenco = [];
  const perAttivita = {};
  presenze.forEach(function (t) {
    if (Utilities.formatDate(t.entrata, fuso_(), 'yyyy-MM') !== chiave) return;
    let ore = null;
    if (t.uscita instanceof Date) {
      ore = (typeof t.durata_ore === 'number' && t.durata_ore > 0) ? t.durata_ore : (t.uscita.getTime() - t.entrata.getTime()) / 3600000;
      if (ore < 0) ore = null;
    }
    const conteggiate = ore === null ? null : arrotondaQuarto_(ore);
    if (conteggiate === null) mancanti++; else totale += conteggiate;
    const codice = String(t.attivita || '').toUpperCase();
    if (conteggiate !== null) perAttivita[codice] = (perAttivita[codice] || 0) + conteggiate;
    elenco.push({
      attivita: nomeAttivita_(codice),
      ordine: t.entrata.getTime(),
      giorno: giorni[Number(Utilities.formatDate(t.entrata, fuso_(), 'u')) % 7] + ' ' + Utilities.formatDate(t.entrata, fuso_(), 'dd/MM'),
      sede: nomeSede_(t.codice_sede),
      entrata: formattaOra_(t.entrata),
      uscita: t.uscita instanceof Date ? formattaOra_(t.uscita) : '',
      ore: conteggiate === null ? '' : oreMinuti_(conteggiate),
      mancante: conteggiate === null,
      manuale: siNo_(t.manuale)
    });
  });
  elenco.sort(function (a, b) { return b.ordine - a.ordine; });
  return {
    titolo: nomiMesi[mese - 1] + ' ' + anno,
    totale: oreMinuti_(totale),
    totaleDecimale: arrotonda2_(totale),
    perAttivita: ordineAttivita_(Object.keys(perAttivita)).map(function (codice) {
      return { nome: nomeAttivita_(codice), totale: oreMinuti_(perAttivita[codice]), totaleDecimale: arrotonda2_(perAttivita[codice]) };
    }),
    mancanti: mancanti,
    presenze: elenco
  };
}

function rifiuta_(riga, esito, messaggio) {
  riga.esito = esito;
  aggiungiRiga_(FOGLIO_TIMBRATURE, riga);
  return { ok: false, esito: esito, messaggio: messaggio };
}

// ---------------------------------------------------------------------------
// Regole: distanza, collaboratori, sedi, presenze
// ---------------------------------------------------------------------------

/**
 * Distanza in metri tra due punti (formula dell'emisenoverso).
 */
function distanzaMetri_(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const rad = function (g) { return g * Math.PI / 180; };
  const dLat = rad(lat2 - lat1);
  const dLon = rad(lon2 - lon1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(rad(lat1)) * Math.cos(rad(lat2)) * Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

/**
 * Regola della distanza:
 *  - la distanza, tolta la precisione dichiarata dal telefono, deve essere entro il raggio della sede;
 *  - in ogni caso la distanza non può superare la distanza massima assoluta della sede.
 * Con i valori iniziali (raggio e distanza massima di 100 m) è valida ogni timbratura entro 100 m dall'ingresso.
 * Con un raggio più stretto, es. 10 m: telefono a 28 m con precisione 20 m → 28 − 20 = 8 m → valida.
 */
function verificaDistanza_(distanza, precisione, raggio, distanzaMax) {
  const r = isFinite(raggio) && raggio > 0 ? raggio : 100;
  const max = isFinite(distanzaMax) && distanzaMax > 0 ? distanzaMax : 100;
  const corretta = Math.max(0, distanza - (precisione || 0));
  return { valida: corretta <= r && distanza <= max, distanzaCorretta: corretta };
}

function trovaCollaboratore_(codice) {
  const c = String(codice || '').trim().toUpperCase();
  if (!c) return null;
  const righe = leggiFoglio_(FOGLIO_COLLABORATORI);
  for (let i = 0; i < righe.length; i++) {
    const r = righe[i];
    if (String(r.codice_attivazione).trim().toUpperCase() === c && siNo_(r.attivo)) return r;
  }
  return null;
}

function trovaSedeDaQr_(testoQr) {
  const parti = String(testoQr || '').trim().split(':');
  if (parti.length !== 3 || parti[0] !== PREFISSO_QR) return null;
  const codiceSede = parti[1].toUpperCase();
  const segreto = parti[2].toUpperCase();
  const sedi = leggiFoglio_(FOGLIO_SEDI);
  for (let i = 0; i < sedi.length; i++) {
    const s = sedi[i];
    if (String(s.codice_sede).toUpperCase() === codiceSede && String(s.segreto_qr).toUpperCase() === segreto && s.segreto_qr !== '') return s;
  }
  return null;
}

function nomeSede_(codiceSede) {
  const sedi = leggiFoglio_(FOGLIO_SEDI);
  for (let i = 0; i < sedi.length; i++) {
    if (sedi[i].codice_sede === codiceSede) return sedi[i].nome_sede || codiceSede;
  }
  return codiceSede;
}

function trovaPresenzaAperta_(idCollaboratore) {
  const presenze = leggiFoglio_(FOGLIO_PRESENZE);
  for (let i = presenze.length - 1; i >= 0; i--) {
    const t = presenze[i];
    if (t.id_collaboratore === idCollaboratore && t.stato === STATO_APERTO && t.entrata instanceof Date) return t;
  }
  return null;
}

/**
 * Un'entrata rimasta aperta più a lungo di "ore_max_presenza" viene chiusa come USCITA MANCANTE:
 * non conta ore finché la segreteria non inserisce l'orario di uscita.
 */
function chiudiEntrateScadutePer_(idCollaboratore) {
  const oreMax = Number(impostazione_('ore_max_presenza')) || 12;
  const limite = Date.now() - oreMax * 3600000;
  const presenze = leggiFoglio_(FOGLIO_PRESENZE);
  let chiusi = 0;
  presenze.forEach(function (t) {
    if ((idCollaboratore === null || t.id_collaboratore === idCollaboratore) &&
      t.stato === STATO_APERTO && t.entrata instanceof Date && t.entrata.getTime() < limite) {
      aggiornaRiga_(FOGLIO_PRESENZE, t._riga, { stato: STATO_USCITA_MANCANTE, nota: 'Chiuso in automatico: uscita non timbrata' });
      chiusi++;
    }
  });
  return chiusi;
}

// ---------------------------------------------------------------------------
// Attività (foglio Attivita)
// ---------------------------------------------------------------------------

/** Attività attive del foglio Attivita, nell'ordine del foglio: [{codice, nome}]. */
function elencoAttivita_() {
  return leggiFoglio_(FOGLIO_ATTIVITA)
    .filter(function (a) { return String(a.codice_attivita).trim() && siNo_(a.attiva); })
    .map(function (a) {
      const codice = String(a.codice_attivita).trim().toUpperCase();
      return { codice: codice, nome: String(a.nome_attivita || codice).trim() };
    });
}

/**
 * Attività che il collaboratore può scegliere all'entrata.
 * Colonna attivita del foglio Collaboratori: codici separati da virgola (es. ARTISTICA, ACROBATICA).
 * Se è vuota, il collaboratore può scegliere tra tutte le attività attive.
 */
function attivitaDi_(collaboratore) {
  const tutte = elencoAttivita_();
  const sue = String(collaboratore.attivita || '').toUpperCase().split(/[,;]/)
    .map(function (x) { return x.trim(); }).filter(String);
  if (!sue.length) return tutte;
  const filtrate = tutte.filter(function (a) { return sue.indexOf(a.codice) >= 0; });
  return filtrate.length ? filtrate : tutte;
}

/** Nome leggibile di un'attività dal suo codice; presenza senza attività → "Da assegnare". */
function nomeAttivita_(codice) {
  const c = String(codice || '').trim().toUpperCase();
  if (!c) return 'Da assegnare';
  const a = leggiFoglio_(FOGLIO_ATTIVITA).filter(function (x) { return String(x.codice_attivita).trim().toUpperCase() === c; })[0];
  return a ? String(a.nome_attivita || c).trim() : c;
}

/** Ordina dei codici attività come nel foglio Attivita; gli sconosciuti dopo, "Da assegnare" per ultimo. */
function ordineAttivita_(codici) {
  const ordine = leggiFoglio_(FOGLIO_ATTIVITA).map(function (a) { return String(a.codice_attivita).trim().toUpperCase(); });
  const pos = function (c) { return c === '' ? 9999 : (ordine.indexOf(c) < 0 ? 9000 : ordine.indexOf(c)); };
  return codici.slice().sort(function (a, b) { return pos(a) - pos(b); });
}

function chiudiEntrateScadute() {
  const n = chiudiEntrateScadutePer_(null);
  SpreadsheetApp.getUi().alert(n === 0 ? 'Nessuna entrata da chiudere.' : 'Entrate chiuse come USCITA MANCANTE: ' + n);
}

function descriviPresenza_(t) {
  return {
    sede: nomeSede_(t.codice_sede), entrata: formattaOra_(t.entrata),
    data: Utilities.formatDate(t.entrata, fuso_(), 'dd/MM/yyyy'),
    attivita: t.attivita ? nomeAttivita_(t.attivita) : ''
  };
}

// ---------------------------------------------------------------------------
// Configurazione iniziale e codici
// ---------------------------------------------------------------------------

function configuraFogli() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Europe/Rome');
  Object.keys(INTESTAZIONI).forEach(function (nome) {
    if (nome === FOGLIO_PRESENZE) return; // sta nel file Registro Presenze
    let foglio = ss.getSheetByName(nome);
    if (!foglio) foglio = ss.insertSheet(nome);
    const intestazioni = INTESTAZIONI[nome];
    foglio.getRange(1, 1, 1, intestazioni.length).setValues([intestazioni]).setFontWeight('bold');
    foglio.setFrozenRows(1);
  });

  const imp = ss.getSheetByName(FOGLIO_IMPOSTAZIONI);
  // fino alla v1.3 l'impostazione si chiamava ore_max_turno
  leggiFoglio_(FOGLIO_IMPOSTAZIONI).forEach(function (r) {
    if (r.chiave === 'ore_max_' + 'turno') imp.getRange(r._riga, 1).setValue('ore_max_presenza');
  });
  const esistenti = leggiFoglio_(FOGLIO_IMPOSTAZIONI).map(function (r) { return r.chiave; });
  IMPOSTAZIONI_INIZIALI.forEach(function (riga) {
    if (esistenti.indexOf(riga[0]) < 0) imp.appendRow(riga);
  });
  if (leggiFoglio_(FOGLIO_ATTIVITA).length === 0) {
    const att = ss.getSheetByName(FOGLIO_ATTIVITA);
    ATTIVITA_INIZIALI.forEach(function (riga) { att.appendRow(riga); });
  }

  // Formati di data e ora leggibili
  ss.getSheetByName(FOGLIO_TIMBRATURE).getRange('A2:A').setNumberFormat(FORMATO_DATA_ORA);
  ss.getSheetByName(FOGLIO_SEDI).getRange('C2:D').setNumberFormat('0.000000');

  // Menu a tendina per i campi SÌ/NO
  const siNo = SpreadsheetApp.newDataValidation().requireValueInList(['SÌ', 'NO'], true).build();
  ss.getSheetByName(FOGLIO_COLLABORATORI).getRange('D2:D').setDataValidation(siNo);
  ss.getSheetByName(FOGLIO_ATTIVITA).getRange('C2:C').setDataValidation(siNo);

  // File separato Registro Presenze per la segreteria
  preparaRegistro_();

  const vecchio = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (vecchio && vecchio.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(vecchio);

  SpreadsheetApp.getUi().alert('Fogli pronti, compreso il file "' + NOME_FILE_REGISTRO + '" per la segreteria.\n' +
    'Ora compila Sedi e Collaboratori, poi usa i punti 2 e 3 del menu Presenze.');
}

/**
 * Per ogni collaboratore senza codice: crea l'identificativo (se manca), il codice di attivazione
 * e il link personale. Per sostituire il codice di qualcuno (telefono perso), basta cancellarlo e rilanciare.
 */
function generaCodiciCollaboratori() {
  const url = String(impostazione_('url_webapp') || '').trim();
  const righe = leggiFoglio_(FOGLIO_COLLABORATORI);
  const codiciUsati = righe.map(function (r) { return String(r.codice_attivazione); });
  let maxId = 0;
  righe.forEach(function (r) {
    const m = String(r.id_collaboratore).match(/^C(\d+)$/);
    if (m) maxId = Math.max(maxId, Number(m[1]));
  });
  let nuovi = 0;
  righe.forEach(function (r) {
    if (!String(r.cognome_nome).trim()) return;
    const modifiche = {};
    if (!r.id_collaboratore) { maxId++; modifiche.id_collaboratore = 'C' + ('00' + maxId).slice(-3); }
    let codice = String(r.codice_attivazione).trim();
    if (!codice) {
      do { codice = codiceCasuale_(8); } while (codiciUsati.indexOf(codice) >= 0);
      codiciUsati.push(codice);
      modifiche.codice_attivazione = codice;
      nuovi++;
    }
    if (!r.attivo) modifiche.attivo = 'SÌ';
    modifiche.link_attivazione = url ? url.replace(/\/?$/, '/') + '?codice=' + codice : '(compila url_webapp in Impostazioni)';
    aggiornaRiga_(FOGLIO_COLLABORATORI, r._riga, modifiche);
  });
  aggiornaElenchiRegistro_();
  SpreadsheetApp.getUi().alert('Codici nuovi creati: ' + nuovi + (url ? '' : '\nAttenzione: manca url_webapp in Impostazioni, i link non sono completi.'));
}

/**
 * Per ogni sede senza codice segreto: lo crea e scrive il contenuto del QR da stampare.
 * Per invalidare un QR (fotografato e fatto circolare), cancella segreto_qr e rilancia: poi ristampa il QR.
 */
function generaCodiciQr() {
  const raggio = Number(impostazione_('raggio_default_m')) || 100;
  const max = Number(impostazione_('distanza_max_default_m')) || 100;
  const sedi = leggiFoglio_(FOGLIO_SEDI);
  let nuovi = 0;
  sedi.forEach(function (s) {
    if (!String(s.codice_sede).trim()) return;
    const modifiche = {};
    const codiceSede = String(s.codice_sede).trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '');
    if (codiceSede !== s.codice_sede) modifiche.codice_sede = codiceSede;
    let segreto = String(s.segreto_qr).trim();
    if (!segreto) { segreto = codiceCasuale_(8); modifiche.segreto_qr = segreto; nuovi++; }
    if (s.raggio_m === '') modifiche.raggio_m = raggio;
    if (s.distanza_max_m === '') modifiche.distanza_max_m = max;
    modifiche.contenuto_qr = PREFISSO_QR + ':' + codiceSede + ':' + segreto;
    aggiornaRiga_(FOGLIO_SEDI, s._riga, modifiche);
  });
  aggiornaElenchiRegistro_();
  SpreadsheetApp.getUi().alert('Codici QR nuovi: ' + nuovi + '\nCopia il contenuto_qr di ogni sede nella pagina di stampa dei QR.');
}

function codiceCasuale_(lunghezza) {
  let s = '';
  for (let i = 0; i < lunghezza; i++) s += ALFABETO_CODICI.charAt(Math.floor(Math.random() * ALFABETO_CODICI.length));
  return s;
}

// ---------------------------------------------------------------------------
// Riepilogo mensile ed Excel
// ---------------------------------------------------------------------------

function riepilogoMeseDaMenu() {
  const periodo = chiediMese_('Riepilogo di un mese');
  if (!periodo) return;
  const nomi = creaRiepilogo_(periodo.anno, periodo.mese);
  SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(nomi.riepilogo));
  SpreadsheetApp.getUi().alert('Creati i fogli "' + nomi.riepilogo + '" e "' + nomi.dettaglio +
    '".\nPer l\'Excel: File → Scarica → Microsoft Excel, oppure usa "Invia per email il riepilogo".');
}

function inviaRiepilogoDaMenu() {
  const periodo = chiediMese_('Invia il riepilogo per email');
  if (!periodo) return;
  const destinatario = inviaRiepilogo_(periodo.anno, periodo.mese);
  SpreadsheetApp.getUi().alert('Riepilogo inviato a ' + destinatario);
}

function chiediMese_(titolo) {
  const ui = SpreadsheetApp.getUi();
  const oggi = new Date();
  const proposta = Utilities.formatDate(oggi, fuso_(), 'MM/yyyy');
  const r = ui.prompt(titolo, 'Mese e anno nel formato MM/AAAA (es. ' + proposta + ')', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return null;
  const m = r.getResponseText().trim().match(/^(\d{1,2})\/(\d{4})$/);
  if (!m || Number(m[1]) < 1 || Number(m[1]) > 12) { ui.alert('Formato non valido. Esempio: ' + proposta); return null; }
  return { mese: Number(m[1]), anno: Number(m[2]) };
}

/**
 * Calcola le ore del mese per ogni collaboratore.
 * Regole:
 *  - una presenza appartiene al mese della sua entrata;
 *  - se ha entrata e uscita conta le sue ore (durata_ore, oppure uscita − entrata per le presenze inserite a mano);
 *  - ogni presenza viene arrotondata al quarto d'ora più vicino (fino a 7 minuti per difetto, da 8 in su per eccesso)
 *    e il totale del mese è la somma delle presenze arrotondate (ore conteggiate);
 *  - se manca l'uscita non conta ore e viene segnalato come uscita mancante;
 *  - le ore conteggiate sono divise per attività (una colonna per attività del foglio Attivita);
 *    le presenze senza attività finiscono nella colonna "Da assegnare".
 */
function calcolaRiepilogo_(anno, mese) {
  const inizio = new Date(anno, mese - 1, 1).getTime();
  const fine = new Date(anno, mese, 1).getTime();
  const collaboratori = leggiFoglio_(FOGLIO_COLLABORATORI).filter(function (c) { return String(c.cognome_nome).trim(); });
  const perId = {};
  collaboratori.forEach(function (c) {
    perId[c.id_collaboratore] = { cognome_nome: c.cognome_nome, attivo: siNo_(c.attivo), complete: 0, ore: 0, conteggiate: 0, mancanti: 0, manuali: 0, perAttivita: {} };
  });
  const dettaglio = [];
  const codiciUsati = elencoAttivita_().map(function (a) { return a.codice; });
  leggiFoglio_(FOGLIO_PRESENZE).forEach(function (t) {
    if (!(t.entrata instanceof Date)) return;
    const e = t.entrata.getTime();
    if (e < inizio || e >= fine) return;
    if (!perId[t.id_collaboratore]) {
      perId[t.id_collaboratore] = { cognome_nome: t.cognome_nome || t.id_collaboratore, attivo: true, complete: 0, ore: 0, conteggiate: 0, mancanti: 0, manuali: 0, perAttivita: {} };
    }
    const p = perId[t.id_collaboratore];
    let ore = null;
    if (t.uscita instanceof Date) {
      ore = (typeof t.durata_ore === 'number' && t.durata_ore > 0) ? t.durata_ore : (t.uscita.getTime() - e) / 3600000;
      if (ore < 0) ore = null;
    }
    const conteggiate = ore === null ? null : arrotondaQuarto_(ore);
    const codiceAttivita = String(t.attivita || '').toUpperCase();
    if (codiciUsati.indexOf(codiceAttivita) < 0) codiciUsati.push(codiceAttivita);
    if (ore === null) { p.mancanti++; } else {
      p.complete++; p.ore += ore; p.conteggiate += conteggiate;
      p.perAttivita[codiceAttivita] = (p.perAttivita[codiceAttivita] || 0) + conteggiate;
    }
    if (siNo_(t.manuale)) p.manuali++;
    dettaglio.push([
      p.cognome_nome, nomeSede_(t.codice_sede), nomeAttivita_(codiceAttivita), t.entrata, t.uscita instanceof Date ? t.uscita : '',
      ore === null ? '' : arrotonda2_(ore), ore === null ? 'Uscita mancante' : oreMinuti_(ore),
      conteggiate === null ? '' : conteggiate, conteggiate === null ? '' : oreMinuti_(conteggiate),
      siNo_(t.manuale) ? 'SÌ' : 'NO', t.nota || ''
    ]);
  });
  // Colonne per attività: quelle del foglio Attivita, poi eventuali altre trovate nelle presenze, poi "Da assegnare"
  const colonne = ordineAttivita_(codiciUsati.filter(function (c) {
    return c !== '' || Object.keys(perId).some(function (id) { return perId[id].perAttivita[''] > 0; });
  }));
  const righe = Object.keys(perId).map(function (id) { return perId[id]; })
    .filter(function (p) { return p.attivo || p.complete > 0 || p.mancanti > 0; })
    .sort(function (a, b) { return String(a.cognome_nome).localeCompare(String(b.cognome_nome), 'it'); })
    .map(function (p) {
      return [p.cognome_nome, p.complete]
        .concat(colonne.map(function (c) { return arrotonda2_(p.perAttivita[c] || 0); }))
        .concat([arrotonda2_(p.conteggiate), oreMinuti_(p.conteggiate), arrotonda2_(p.ore), oreMinuti_(p.ore), p.mancanti, p.manuali]);
    });
  dettaglio.sort(function (a, b) {
    return String(a[0]).localeCompare(String(b[0]), 'it') || (a[3].getTime() - b[3].getTime());
  });
  const intestazioni = ['Cognome e nome', 'Presenze con entrata e uscita']
    .concat(colonne.map(function (c) { return 'Ore ' + nomeAttivita_(c) + ' (decimali)'; }))
    .concat(['Totale ore conteggiate (decimali)', 'Totale ore conteggiate (ore e minuti)', 'Ore effettive (decimali)',
      'Ore effettive (ore e minuti)', 'Presenze con uscita mancante', 'Presenze inserite a mano']);
  return { intestazioni: intestazioni, colonneAttivita: colonne.length, righe: righe, dettaglio: dettaglio };
}

function creaRiepilogo_(anno, mese) {
  const ss = SpreadsheetApp.getActive();
  const etichetta = anno + '-' + ('0' + mese).slice(-2);
  const nomeMese = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto',
    'settembre', 'ottobre', 'novembre', 'dicembre'][mese - 1];
  const dati = calcolaRiepilogo_(anno, mese);

  const nomeRiep = 'Riepilogo ' + etichetta;
  const riep = foglioPulito_(ss, nomeRiep);
  riep.getRange(1, 1).setValue('Ore lavorate – ' + nomeMese + ' ' + anno + ' – Ginnastica Artistica Treviolo').setFontWeight('bold');
  riep.getRange(2, 1).setValue('Generato il ' + formattaDataOra_(new Date()));
  const intRiep = dati.intestazioni;
  const n = dati.colonneAttivita;
  riep.getRange(4, 1, 1, intRiep.length).setValues([intRiep]).setFontWeight('bold');
  if (dati.righe.length) {
    riep.getRange(5, 1, dati.righe.length, intRiep.length).setValues(dati.righe);
    riep.getRange(5, 3, dati.righe.length, n + 1).setNumberFormat('0.00');
    riep.getRange(5, 5 + n, dati.righe.length, 1).setNumberFormat('0.00');
  }
  riep.autoResizeColumns(1, intRiep.length);

  const nomeDett = 'Dettaglio ' + etichetta;
  const dett = foglioPulito_(ss, nomeDett);
  const intDett = ['Cognome e nome', 'Sede', 'Attività', 'Entrata', 'Uscita', 'Ore effettive (decimali)', 'Ore effettive (ore e minuti)', 'Ore conteggiate (decimali)', 'Ore conteggiate (ore e minuti)', 'Inserito a mano', 'Nota'];
  dett.getRange(1, 1, 1, intDett.length).setValues([intDett]).setFontWeight('bold');
  if (dati.dettaglio.length) {
    dett.getRange(2, 1, dati.dettaglio.length, intDett.length).setValues(dati.dettaglio);
    dett.getRange(2, 4, dati.dettaglio.length, 2).setNumberFormat(FORMATO_DATA_ORA);
    dett.getRange(2, 6, dati.dettaglio.length, 1).setNumberFormat('0.00');
    dett.getRange(2, 8, dati.dettaglio.length, 1).setNumberFormat('0.00');
  }
  dett.setFrozenRows(1);
  dett.autoResizeColumns(1, intDett.length);
  return { riepilogo: nomeRiep, dettaglio: nomeDett };
}

function foglioPulito_(ss, nome) {
  let f = ss.getSheetByName(nome);
  if (f) f.clear(); else f = ss.insertSheet(nome);
  return f;
}

/**
 * Crea il riepilogo, lo esporta in Excel (.xlsx) e lo invia per email.
 * L'Excel contiene due fogli: il riepilogo per collaboratore e il dettaglio delle presenze.
 */
function inviaRiepilogo_(anno, mese) {
  const ss = SpreadsheetApp.getActive();
  const nomi = creaRiepilogo_(anno, mese);
  const etichetta = anno + '-' + ('0' + mese).slice(-2);

  const temp = SpreadsheetApp.create('Presenze GAT ' + etichetta);
  ss.getSheetByName(nomi.riepilogo).copyTo(temp).setName('Riepilogo');
  ss.getSheetByName(nomi.dettaglio).copyTo(temp).setName('Dettaglio');
  temp.deleteSheet(temp.getSheets()[0]);
  SpreadsheetApp.flush();

  const url = 'https://docs.google.com/spreadsheets/d/' + temp.getId() + '/export?format=xlsx';
  const excel = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName(etichetta + '_Presenze_GAT.xlsx');
  DriveApp.getFileById(temp.getId()).setTrashed(true);

  // Una o più caselle separate da virgola o punto e virgola (es. contabilità e segreteria)
  const destinatario = String(impostazione_('email_riepilogo') || Session.getEffectiveUser().getEmail())
    .split(/[,;]/).map(function (x) { return x.trim(); }).filter(String).join(',');
  MailApp.sendEmail({
    to: destinatario,
    subject: 'Presenze GAT – ore lavorate ' + etichetta,
    body: 'In allegato il riepilogo delle ore lavorate nel mese ' + etichetta + '.\n\n' +
      'Foglio "Riepilogo": ore totali per collaboratore.\n' +
      'Foglio "Dettaglio": ogni presenza con entrata, uscita e durata.\n\n' +
      'Le presenze con uscita mancante non sono conteggiate: completale nel file Registro Presenze e rigenera il riepilogo.',
    attachments: [excel]
  });
  return destinatario;
}

/**
 * Invio automatico: un controllo ogni sera alle 23.
 * Se domani è il primo del mese, chiude le entrate scadute e invia il riepilogo del mese che sta finendo.
 */
function attivaInvioAutomatico() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'controlloFineMese') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('controlloFineMese').timeBased().everyDays(1).atHour(23).create();
  SpreadsheetApp.getUi().alert('Invio automatico attivo: l\'ultimo giorno di ogni mese, verso le 23, arriva l\'Excel a ' + impostazione_('email_riepilogo'));
}

function controlloFineMese() {
  const oggi = new Date();
  const domani = new Date(oggi.getTime() + 24 * 3600000);
  if (Number(Utilities.formatDate(domani, fuso_(), 'd')) !== 1) return;
  chiudiEntrateScadutePer_(null);
  inviaRiepilogo_(Number(Utilities.formatDate(oggi, fuso_(), 'yyyy')), Number(Utilities.formatDate(oggi, fuso_(), 'M')));
}

// ---------------------------------------------------------------------------
// File Registro Presenze (per la segreteria)
// ---------------------------------------------------------------------------

/**
 * Crea il file Registro Presenze se manca e lo prepara:
 *  1. crea il file con la scheda "Entrate e uscite" e ne salva l'identificativo in Impostazioni;
 *  2. sposta lì le righe della vecchia scheda Turni (versioni fino alla 1.3) e la elimina;
 *  3. imposta i formati di data e ora e i menu a tendina;
 *  4. installa l'attivatore che ricalcola le ore quando la segreteria modifica una riga.
 */
function preparaRegistro_() {
  const ss = SpreadsheetApp.getActive();
  const intestazioni = INTESTAZIONI[FOGLIO_PRESENZE];
  let registro = registro_();
  if (!registro) {
    registro = SpreadsheetApp.create(NOME_FILE_REGISTRO);
    registro.setSpreadsheetTimeZone('Europe/Rome');
    registro.getSheets()[0].setName(FOGLIO_PRESENZE);
    const riga = leggiFoglio_(FOGLIO_IMPOSTAZIONI).filter(function (r) { return r.chiave === 'id_registro_presenze'; })[0];
    aggiornaRiga_(FOGLIO_IMPOSTAZIONI, riga._riga, { valore: registro.getId() });
    registroAperto_ = registro;
  }
  const foglio = registro.getSheetByName(FOGLIO_PRESENZE) || registro.insertSheet(FOGLIO_PRESENZE);
  foglio.getRange(1, 1, 1, intestazioni.length).setValues([intestazioni]).setFontWeight('bold');
  foglio.setFrozenRows(1);

  // Righe della vecchia scheda Turni (fino alla v1.3): si copiano nel Registro e la scheda si elimina
  const vecchio = ss.getSheetByName(FOGLIO_VECCHIO_V13);
  if (vecchio) {
    const valori = vecchio.getDataRange().getValues();
    const intVecchie = (valori[0] || []).map(String);
    const righe = valori.slice(1)
      .filter(function (r) { return r.some(function (v) { return v !== ''; }); })
      .map(function (r) { return intestazioni.map(function (h) { const j = intVecchie.indexOf(h); return j < 0 ? '' : r[j]; }); });
    if (righe.length) foglio.getRange(foglio.getLastRow() + 1, 1, righe.length, intestazioni.length).setValues(righe);
    ss.deleteSheet(vecchio);
  }

  foglio.getRange('D2:E').setNumberFormat(FORMATO_DATA_ORA);
  foglio.getRange('F2:F').setNumberFormat('0.00');
  foglio.getRange('J2:J').setNumberFormat('0.00');
  aggiornaElenchiRegistro_();

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'quandoModificato') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('quandoModificato').forSpreadsheet(registro.getId()).onEdit().create();
  return registro;
}

/**
 * Menu a tendina della scheda "Entrate e uscite": cognome e nome, sede, attività, stato, SÌ/NO.
 * Gli elenchi sono copiati dai fogli Collaboratori, Sedi e Attivita: dopo aver aggiunto
 * una persona, una sede o un'attività usa il menu "Aggiorna gli elenchi del Registro Presenze".
 */
function aggiornaElenchiRegistro_() {
  const foglio = foglio_(FOGLIO_PRESENZE);
  if (!foglio) return;
  const elenco = function (valori) {
    return SpreadsheetApp.newDataValidation().requireValueInList(valori.length ? valori : ['-'], true).build();
  };
  const nomi = leggiFoglio_(FOGLIO_COLLABORATORI).map(function (c) { return String(c.cognome_nome).trim(); }).filter(String);
  const sedi = leggiFoglio_(FOGLIO_SEDI).map(function (s) { return String(s.codice_sede).trim(); }).filter(String);
  const attivita = elencoAttivita_().map(function (a) { return a.codice; });
  foglio.getRange('B2:B').setDataValidation(elenco(nomi));
  foglio.getRange('C2:C').setDataValidation(elenco(sedi));
  foglio.getRange('G2:G').setDataValidation(elenco([STATO_APERTO, STATO_CHIUSO, STATO_USCITA_MANCANTE]));
  foglio.getRange('H2:H').setDataValidation(elenco(['SÌ', 'NO']));
  foglio.getRange('K2:K').setDataValidation(elenco(attivita));
}

function aggiornaElenchiRegistro() {
  aggiornaElenchiRegistro_();
  SpreadsheetApp.getUi().alert('Elenchi del Registro Presenze aggiornati (collaboratori, sedi, attività).');
}

// ---------------------------------------------------------------------------
// Utilità per leggere e scrivere i fogli
// ---------------------------------------------------------------------------

/**
 * Restituisce la scheda con quel nome: "Entrate e uscite" sta nel file Registro Presenze,
 * tutte le altre nel Foglio Presenze GAT.
 */
function foglio_(nome) {
  if (nome !== FOGLIO_PRESENZE) return SpreadsheetApp.getActive().getSheetByName(nome);
  const registro = registro_();
  return registro ? registro.getSheetByName(FOGLIO_PRESENZE) : null;
}

let registroAperto_ = null;
/** Il file Registro Presenze (identificativo in Impostazioni → id_registro_presenze), oppure null. */
function registro_() {
  if (registroAperto_) return registroAperto_;
  const id = String(impostazione_('id_registro_presenze') || '').trim();
  if (!id) return null;
  registroAperto_ = SpreadsheetApp.openById(id);
  return registroAperto_;
}

/** Legge un foglio e restituisce un oggetto per riga, con i nomi delle colonne e il numero di riga (_riga). */
function leggiFoglio_(nome) {
  const foglio = foglio_(nome);
  if (!foglio) return [];
  const valori = foglio.getDataRange().getValues();
  if (valori.length < 2) return [];
  const intestazioni = valori[0].map(String);
  const righe = [];
  for (let i = 1; i < valori.length; i++) {
    const r = { _riga: i + 1 };
    let vuota = true;
    intestazioni.forEach(function (h, j) {
      r[h] = valori[i][j] === undefined ? '' : valori[i][j];
      if (r[h] !== '') vuota = false;
    });
    if (!vuota) righe.push(r);
  }
  return righe;
}

function aggiungiRiga_(nome, oggetto) {
  const foglio = foglio_(nome);
  const intestazioni = INTESTAZIONI[nome];
  foglio.appendRow(intestazioni.map(function (h) { return oggetto[h] === undefined ? '' : oggetto[h]; }));
}

function aggiornaRiga_(nome, numeroRiga, modifiche) {
  const foglio = foglio_(nome);
  const intestazioni = INTESTAZIONI[nome];
  Object.keys(modifiche).forEach(function (campo) {
    const col = intestazioni.indexOf(campo);
    if (col >= 0) foglio.getRange(numeroRiga, col + 1).setValue(modifiche[campo]);
  });
}

function impostazione_(chiave) {
  const righe = leggiFoglio_(FOGLIO_IMPOSTAZIONI);
  for (let i = 0; i < righe.length; i++) if (righe[i].chiave === chiave) return righe[i].valore;
  return '';
}

function siNo_(v) {
  if (v === true) return true;
  const s = String(v).trim().toUpperCase();
  return s === 'SÌ' || s === 'SI' || s === 'SÍ' || s === 'S' || s === 'TRUE' || s === 'X';
}

function fuso_() { return 'Europe/Rome'; }
function formattaOra_(d) { return Utilities.formatDate(d, fuso_(), 'HH:mm'); }
function formattaDataOra_(d) { return Utilities.formatDate(d, fuso_(), FORMATO_DATA_ORA); }
function arrotonda2_(n) { return Math.round(n * 100) / 100; }

/**
 * Arrotonda una durata (in ore) al quarto d'ora più vicino.
 * Prima si arrotonda al minuto, poi: resto fino a 7 minuti → per difetto, da 8 minuti → per eccesso.
 * Esempi: 1 h 06 min → 1 h 00; 1 h 08 min → 1 h 15; 52 min → 45 min; 53 min → 1 h 00.
 */
function arrotondaQuarto_(ore) {
  const minuti = Math.round(ore * 60);
  return Math.round(minuti / 15) * 15 / 60;
}

/** 1.5 → "1 h 30 min" */
function oreMinuti_(ore) {
  const minuti = Math.round(ore * 60);
  const h = Math.floor(minuti / 60);
  const m = minuti % 60;
  return h + ' h ' + (m < 10 ? '0' : '') + m + ' min';
}
