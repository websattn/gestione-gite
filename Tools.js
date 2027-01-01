function cancellaEventiCalendarioPrincipale() {
  const DRY_RUN = false; // Metti false SOLO quando sei sicuro di voler eliminare davvero

  // Imposta l'intervallo di date (es. dal 1° gennaio 2026 al 31 dicembre 2026)
  const dataInizio = new Date("2026-01-01T00:00:00");
  const dataFine   = new Date("2027-12-31T23:59:59");

  const cal = CalendarApp.getDefaultCalendar();
  const eventi = cal.getEvents(dataInizio, dataFine);

  Logger.log(`Eventi trovati tra ${dataInizio.toISOString()} e ${dataFine.toISOString()}: ${eventi.length}`);

  let eliminati = 0;

  // Scorre all'indietro per evitare problemi con raccolte/indici durante la rimozione
  for (let i = eventi.length - 1; i >= 0; i--) {
    const ev = eventi[i];
    const titolo = ev.getTitle();
    const inizio = ev.getStartTime();

    if (DRY_RUN) {
      Logger.log(`[DRY RUN] Eliminerei: "${titolo}" (${inizio})`);
    } else {
      ev.deleteEvent();
      eliminati++;
      Logger.log(`Eliminato: "${titolo}" (${inizio})`);
    }
  }

  Logger.log(DRY_RUN
    ? `Prova completata: ${eventi.length} eventi individuati (nessuno eliminato).`
    : `Operazione completata: ${eliminati} eventi eliminati.`);
}

function formattaData(data) {
  if (data instanceof Date) {
    var giorno = data.getDate();
    var mesi = [
      "gennaio", "febbraio", "marzo", "aprile",
      "maggio", "giugno", "luglio", "agosto",
      "settembre", "ottobre", "novembre", "dicembre"
    ];
    var mese = mesi[data.getMonth()];
    var anno = data.getFullYear();
    return giorno + " " + mese + " " + anno;
  } else {
    Logger.log("    Il valore non è un oggetto Date nativo: " + data);
    throw new Error("    Il valore non è un oggetto Date nativo: " + data)
  }
}

function formattaDataOra(ora) {
  if (ora instanceof Date) {
    var giorno = ("0" + ora.getDate()).slice(-2);
    var mese = ("0" + (ora.getMonth() + 1)).slice(-2);
    var anno = ora.getFullYear();
    var ore = ("0" + ora.getHours()).slice(-2);
    var minuti = ("0" + ora.getMinutes()).slice(-2);
    return giorno + "/" + mese + "/" + anno + " alle " + ore + ":" + minuti;
  } else {
    Logger.log("    Il campo 'data' o 'data2' non è un oggetto Date nativo: " + data);
    throw new Error("    Il campo 'data' o 'data2' non è un oggetto Date nativo: " + data)
  }
}

//
function creaCalendariDaFoglio() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Categorie");
  if (!sheet) {
    throw new Error('Foglio "Categorie" non trovato.');
  }

  const rows = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const mappaCalendari = {};

  // Salta la riga di intestazione (indice 0)
  for (let i = 1; i < rows.length; i++) {
    const commissione = String(rows[i][0] || "").trim(); // Colonna A: Commissione
    const coloreHex   = String(rows[i][2] || "").trim(); // Colonna C: Colore (HEX)
    const nickname    = String(rows[i][4] || "").trim(); // Colonna E: Nickname (opzionale)

    if (!commissione) continue;

    const nomeCalendario = nickname ? `SAT TN - ${nickname}` : `SAT TN - ${commissione}`;

    const cal = CalendarApp.createCalendar(nomeCalendario, { timeZone: tz });
    if (coloreHex) {
      cal.setColor(coloreHex);
    }

    mappaCalendari[commissione] = cal.getId();
    Logger.log(`Creato: "${nomeCalendario}" (${coloreHex}) -> ${cal.getId()}`);
  }

  Logger.log("=== COPIA NEL TUO CODICE ===");
  Logger.log("const CALENDARI_CATEGORIA = " + JSON.stringify(mappaCalendari, null, 2) + ";");
}

/**
 * Legge il foglio "Categorie" nello spreadsheet attivo e genera il codice <iframe>
 * per incorporare tutti i calendari in un'unica vista Agenda.
 *
 * @param {Object} [opzioni]
 * @return {string}
 */
function generaIframeDaFoglioCategorie(opzioni) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Categorie");
  if (!sheet) {
    throw new Error('Foglio "Categorie" non trovato nello spreadsheet attivo.');
  }

  const dati = sheet.getDataRange().getValues();
  if (dati.length < 2) {
    throw new Error('Il foglio "Categorie" non contiene righe di dati.');
  }

  const header = dati[0].map(function (h) {
    return String(h || "").trim();
  });
  const idxCommissione = header.indexOf("Commissione");
  const idxHex = header.indexOf("Colore (HEX)");
  const idxNickname = header.indexOf("Nickname");

  if (idxCommissione === -1 || idxHex === -1) {
    throw new Error('Intestazioni mancanti nel foglio "Categorie": richieste "Commissione" e "Colore (HEX)".');
  }

  // Collega la dicitura della colonna "Commissione" (o "Nickname") alla chiave in CALENDARI_CATEGORIA
  const mappaChiaviCalendario = {
    "Escursioni sociali del mercoledì": "escursione sociale del mercoledì",
    "Escursioni sociali del gruppo giovani": "escursione sociale del gruppo giovani",
    "Escursioni sociali della domenica": "escursione sociale della domenica",
    "Escursioni sociali montagna per tutti": "escursione sociale del gruppo montagna per tutti/e",
    "Attività della commissione culturale": "SAT Cultura: le serate del martedì",
    "Attività della commissione botanica": "attività commissione botanica",
    "Attività alpinismo giovanile": "alpinismo giovanile",
    "Trekking": "trekking"
  };

  const vociCalendari = [];

  for (let i = 1; i < dati.length; i++) {
    const riga = dati[i];
    const commissione = String(riga[idxCommissione] || "").trim();
    const colorHex = String(riga[idxHex] || "").trim();
    const nickname = idxNickname !== -1 ? String(riga[idxNickname] || "").trim() : "";

    if (!commissione) {
      continue;
    }

    const chiaveMappa = mappaChiaviCalendario[commissione];
    if (!chiaveMappa) {
      throw new Error(
        'Nessuna corrispondenza in mappaChiaviCalendario per la riga ' + (i + 1) +
        ' ("' + commissione + '"' + (nickname ? ' / ' + nickname : '') + ').'
      );
    }

    const calendarId = CALENDARI_CATEGORIA[chiaveMappa];
    if (!calendarId) {
      throw new Error(
        'ID calendario non trovato in CALENDARI_CATEGORIA per la chiave "' + chiaveMappa +
        '" (riga ' + (i + 1) + ').'
      );
    }

    vociCalendari.push({
      id: calendarId,
      colorHex: colorHex
    });
  }

  if (vociCalendari.length === 0) {
    throw new Error('Nessuna categoria valida trovata nel foglio "Categorie".');
  }

  const iframeHtml = generaIframeCalendariMultipli(vociCalendari, opzioni);
  console.log(iframeHtml);
  return iframeHtml;
}

/**
 * Genera il codice <iframe> per incorporare più calendari di Google Calendar
 * in un'unica vista Agenda.
 *
 * @param {Array<{id: string, colorHex: string}>} vociCalendari
 * @param {Object} [opzioni]
 * @return {string}
 */
function generaIframeCalendariMultipli(vociCalendari, opzioni) {
  const opts = Object.assign({
    height: 650,
    wkst: 2,              // 2 = Lunedì
    ctz: "Europe/Rome",
    hl: "it",
    mode: "AGENDA",
    showPrint: 0,
    showCalendars: 1
  }, opzioni || {});

  const baseUrl = "https://calendar.google.com/calendar/embed";
  const parametriComuni = [
    "height=" + encodeURIComponent(opts.height),
    "wkst=" + encodeURIComponent(opts.wkst),
    "ctz=" + encodeURIComponent(opts.ctz),
    "hl=" + encodeURIComponent(opts.hl),
    "mode=" + encodeURIComponent(opts.mode),
    "showPrint=" + encodeURIComponent(opts.showPrint),
    "showCalendars=" + encodeURIComponent(opts.showCalendars)
  ];

  const parametriCalendari = vociCalendari.map(function (voce) {
    const idPulito = String(voce.id || "").trim();
    const hexPulito = String(voce.colorHex || "").trim().replace(/^#/, "");

    if (!idPulito) {
      throw new Error("ID calendario mancante in una delle voci.");
    }
    if (!/^[0-9a-fA-F]{6}$/.test(hexPulito)) {
      throw new Error('Codice colore HEX non valido ("' + voce.colorHex + '") per il calendario: ' + idPulito);
    }

    return "src=" + encodeURIComponent(idPulito) + "&color=" + encodeURIComponent("#" + hexPulito);
  });

  const srcCompleto = baseUrl + "?" + parametriComuni.concat(parametriCalendari).join("&");

  return [
    "<iframe",
    '  src="' + srcCompleto + '"',
    '  style="border:0; width:100%; height:' + opts.height + 'px;"',
    '  frameborder="0"',
    '  scrolling="no">',
    "</iframe>"
  ].join("\n");
}

// Utilizzata da generaIframeDaFoglioCategorie
function stampaIframeCalendariSAT() {
  // Collega ciascuna voce al proprio ID da CALENDARI_CATEGORIA e al relativo colore HEX
  const configurazioneEmbed = [
    { id: CALENDARI_CATEGORIA["escursione sociale del mercoledì"], colorHex: "#F59A2D" },
    { id: CALENDARI_CATEGORIA["escursione sociale del gruppo giovani"], colorHex: "#ED6B5C" },
    { id: CALENDARI_CATEGORIA["escursione sociale della domenica"], colorHex: "#34A3A4" },
    { id: CALENDARI_CATEGORIA["escursione sociale del gruppo montagna per tutti/e"], colorHex: "#A85A5C" },
    { id: CALENDARI_CATEGORIA["SAT Cultura: le serate del martedì"], colorHex: "#FDC707" },
    { id: CALENDARI_CATEGORIA["attività commissione botanica"], colorHex: "#86BF69" },
    { id: CALENDARI_CATEGORIA["alpinismo giovanile"], colorHex: "#C2D220" },
    { id: CALENDARI_CATEGORIA["trekking"], colorHex: "#60495A" }
  ];

  const iframeHtml = generaIframeCalendariMultipli(configurazioneEmbed, {
    height: 650,
    mode: "AGENDA",
    showCalendars: 1
  });

  console.log(iframeHtml);
  return iframeHtml;
}
