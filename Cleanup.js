function cleanUpByIndex() {
  const i = 151; // Il parametro è il numero di rigna nell'array, non nel foglio. Nel foglio i+1

  const spreadsheetsheetParametri = SpreadsheetApp.getActiveSpreadsheet();
  const sheetParametri = spreadsheetsheetParametri.getSheetByName(CONFIG.SHEET_PARAMETRI);
  const datiParametri = sheetParametri.getDataRange().getValues();
  const coordAttivitaParametri = localizzaNomeAttivita(datiParametri);
  const headers = datiParametri[coordAttivitaParametri.riga];
  const k = coordAttivitaParametri.riga + i;
  const rowValues = datiParametri[k];
  const rowDict = headers.reduce((acc, header, index) => {
    acc[normalizzaStringa(header)] = rowValues[index] !== undefined ? rowValues[index] : "";
    return acc;
  }, {});

  // Rimozione modulo iscrizioni e foglio
  const urlIscrizioni = rowDict[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
  if (urlIscrizioni) {
    try {
      const idIscrizioni = urlIscrizioni.match(/\/d\/([a-zA-Z0-9-_]+)/)[1];
      const formFile = DriveApp.getFileById(idIscrizioni);
      // Tentativo di trovare e cestinare anche il foglio di risposta collegato al Modulo
      try {
        const form = FormApp.openById(idIscrizioni);
        const destinationId = form.getDestinationId();
        if ( destinationId ) {
          var foglioIscrizioni = DriveApp.getFileById(destinationId)
          if (formFile.isTrashed()) {
            Logger.log("    🗑️ Il foglio degli iscritti è già nel cestino");
          } else {
            foglioIscrizioni.setTrashed(true);
            Logger.log("    🗑️ Rimosso foglio risposte delle iscrizioni");
          }
        }
      } catch (errForm) {
        Logger.log("    ℹ️ Nessun foglio risposte collegato o accessibile per il modulo.");
      }
      // Cestina il modulo
      if (formFile.isTrashed()) {
        Logger.log("    🗑️ Il modulo delle iscrizioni è già nel cestino");
      } else {
        formFile.setTrashed(true);
        Logger.log("    🗑️ Modulo di iscrizione spostato nel cestino");
      }
    } catch (e) {
      Logger.log("    ⚠️ Impossibile eliminare il modulo di iscrizione: " + e.message);
    }
  }

  // Rimozione degli aggiornamenti
  const sheetAggiornamenti = spreadsheetsheetParametri.getSheetByName(CONFIG.SHEET_AGGIORNAMENTI);
  const datiAggiornamenti = sheetAggiornamenti.getDataRange().getValues();
  for (let i = datiAggiornamenti.length - 1; i >= 0; i--) {
    const headers = datiAggiornamenti[0];
    const rowValues = datiAggiornamenti[i];
    const aggiornamentoDict = headers.reduce((acc, header, index) => {
      acc[normalizzaStringa(header)] = rowValues[index] !== undefined ? rowValues[index] : "";
      return acc;
    }, {});
    if (aggiornamentoDict[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)] === rowDict[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)]) {
      sheetAggiornamenti.deleteRow(i + 1); //Conversione in indice sul foglio
      Logger.log("    Rimuovo l'aggiornamento " + aggiornamentoDict[normalizzaStringa("Aggiornamento")])
    }
  }

  // Rimozione della locandina
  const urlLocandina = rowDict[normalizzaStringa(CONFIG.COL_LOCANDINA)];
  if (urlLocandina) {
    try {
      const fileId = urlLocandina.match(/\/d\/([a-zA-Z0-9-_]+)/)[1];
      const file = DriveApp.getFileById(fileId);
      if (file.isTrashed()) {
        Logger.log("    🗑️ La locandina è già nel cestino");
      } else {
        file.setTrashed(true); // Sposta nel cestino
        Logger.log("    🗑️ Locandina spostata nel cestino: " + fileId);
      }
    } catch (e) {
      Logger.log("    ⚠️ Impossibile eliminare il File F (potrebbe non esistere): " + e.message);
    }
  }

  // Rimozione dell'evento dal calendario
  const idEventoCalendar = rowDict[normalizzaStringa(CONFIG.COL_CALENDARIO)];
  if (idEventoCalendar) {
    try {
      // Usa il calendario principale dell'utente
      const calendar = CalendarApp.getDefaultCalendar();
      const evento = calendar.getEventById(idEventoCalendar);
      if (evento) {
        evento.deleteEvent();
        Logger.log("    🗑️ Evento di calendario eliminato: " + idEventoCalendar);
      } else {
        Logger.log("    ℹ️ Evento di calendario non trovato con ID: " + idEventoCalendar);
      }
    } catch (e) {
      Logger.log("    ⚠️ Impossibile eliminare l'evento dal calendario: " + e.message);
    }
  }
  // Rimozione della riga
  Logger.log("Rimuovo la riga " + ( i + 1 ) + " dai parametri")
  sheetParametri.deleteRow(i + 1); // Converte l'indice dell'array i indice del foglio
  return i;
}

/**
 * Rimuove risorse collegate (File, Modulo con foglio, Evento Calendar) 
 * e pulisce le righe da un foglio di Google Sheets in base a un identificatore NA.
 *
 * @param {number} numeroRigaRigaMaster - (Opzionale/Informativo) Riga di riferimento nel foglio principale.
 * @param {string} identificatoreNA - Il valore NA da cercare ed eliminare nella colonna cx.
 * @param {string} urlFileF - L'URL o l'ID del file da eliminare da Google Drive.
 * @param {string} urlModuloM - L'URL o l'ID del Modulo Google (Google Form) da eliminare.
 * @param {string} idEventoCalendar - L'ID dell'evento di Google Calendar da eliminare.
 * @param {Spreadsheet} foglioA - L'oggetto Spreadsheet o Sheet (o ID) del foglio A da cui rimuovere le righe.
 * @param {string|number} colonnaCx - La colonna in cui cercare l'identificatore NA (es. "A" o 1).
 */
function pulisciRisorseAssociate(identificatoreNA, urlFileF, urlModuloM, idEventoCalendar, foglioA, colonnaCx) {
  Logger.log("🚀 Avvio pulizia per l'identificatore NA: " + identificatoreNA);

  // 1. RIMOZIONE DEL FILE F DA DRIVE
  if (urlFileF) {
    try {
      const fileId = estraiIdDaUrlOStringa(urlFileF);
      const file = DriveApp.getFileById(fileId);
      file.setTrashed(true); // Sposta nel cestino
      Logger.log("🗑️ File F spostato nel cestino: " + fileId);
    } catch (e) {
      Logger.log("⚠️ Impossibile eliminare il File F (potrebbe non esistere): " + e.message);
    }
  }

  // 2. RIMOZIONE DEL MODULO M E DEL SUO FOGLIO ALLEGATO
  if (urlModuloM) {
    try {
      const formId = estraiIdDaUrlOStringa(urlModuloM);
      const formFile = DriveApp.getFileById(formId);

      // Tentativo di trovare e cestinare anche il foglio di risposta collegato al Modulo
      try {
        const form = FormApp.openById(formId);
        const destinationId = form.getDestinationId();
        if (destinationId) {
          DriveApp.getFileById(destinationId).setTrashed(true);
          Logger.log("🗑️ Foglio risposte del Modulo cestinato: " + destinationId);
        }
      } catch (errForm) {
        Logger.log("ℹ️ Nessun foglio risposte collegato o accessibile per il modulo.");
      }

      // Cestina il modulo
      formFile.setTrashed(true);
      Logger.log("🗑️ Modulo M spostato nel cestino: " + formId);
    } catch (e) {
      Logger.log("⚠️ Impossibile eliminare il Modulo M: " + e.message);
    }
  }

  // 3. RIMOZIONE DELL'EVENTO DA GOOGLE CALENDAR
  if (idEventoCalendar) {
    try {
      // Usa il calendario principale dell'utente
      const calendar = CalendarApp.getDefaultCalendar();
      const evento = calendar.getEventById(idEventoCalendar);
      if (evento) {
        evento.deleteEvent();
        Logger.log("🗑️ Evento di calendario eliminato: " + idEventoCalendar);
      } else {
        Logger.log("ℹ️ Evento di calendario non trovato con ID: " + idEventoCalendar);
      }
    } catch (e) {
      Logger.log("⚠️ Impossibile eliminare l'evento dal calendario: " + e.message);
    }
  }

  // 4. RIMOZIONE DELLE RIGHE DAL FOGLIO A IN BASE A NA NELLA COLONNA CX
  if (foglioA && identificatoreNA) {
    try {
      // Gestisce sia se viene passato lo Spreadsheet, sia lo Sheet diretto
      let sheet = foglioA;
      if (typeof foglioA.getSheetByName === "function") {
        sheet = foglioA.getSheets()[0]; // Prende il primo foglio se viene passato l'intero spreadsheet
      }

      const ultimaRiga = sheet.getLastRow();
      if (ultimaRiga > 0) {
        // Converte la lettera della colonna (es. "C") in numero indice (es. 3) se necessario
        let colIndex = colonnaCx;
        if (typeof colonnaCx === "string") {
          colIndex = columnIndexDaLettera(colonnaCx);
        }

        const dati = sheet.getRange(1, colIndex, ultimaRiga, 1).getValues();
        let righeEliminateCount = 0;

        // Scorre le righe dal basso verso l'alto per evitare sfasamenti di indice durante la cancellazione
        for (let i = dati.length - 1; i >= 0; i--) {
          // Confronta convertendo in stringa per sicurezza (es. "NA123" o numeri)
          if (String(dati[i][0]).trim() === String(identificatoreNA).trim()) {
            sheet.deleteRow(i + 1); // +1 perché l'array parte da 0 ma le righe da 1
            righeEliminateCount++;
          }
        }
        Logger.log(`🧹 Rimossi ${righeEliminateCount} riscontro/i dal Foglio A per l'identificatore: ${identificatoreNA}`);
      }
    } catch (e) {
      Logger.log("⚠️ Errore durante la pulizia delle righe nel Foglio A: " + e.message);
    }
  }
  Logger.log("✨ Processo di pulizia completato.");
}