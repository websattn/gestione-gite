/**
 * Elimina fal foglio parametri una riga di cui è fornito l'indice, spostando prima
 * nel cestino le risorse collegate: 
 * - il modulo di iscrizione, 
 * - il foglio degli iscritti,
 * - gli aggiornamenti registrati per quella gita,
 * - la locandina,
 * - l'evento nel calendario
 */

function cleanUpByIndex(i, ctx) {
  // const i = 151; // Il parametro è il numero di riga nell'array, non nel foglio. Nel foglio i+1

  // Costruisce un dizionario per la riga identificata dall'indice
  const datiParametri = ctx.datiParametri
  const coordAttivitaParametri = localizzaNomeAttivita(datiParametri);
  const headers = datiParametri[coordAttivitaParametri.riga];
  const k = coordAttivitaParametri.riga + i;
  const rowValues = datiParametri[k];
  const rowDict = headers.reduce((acc, header, index) => {
    acc[normalizzaStringa(header)] = rowValues[index] !== undefined ? rowValues[index] : "";
    return acc;
  }, {});

  console.log("  Rimuovo la gita " + rowDict[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)]);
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
  const sheetAggiornamenti = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_AGGIORNAMENTI);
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
      // const calendar = CalendarApp.getDefaultCalendar();
      const calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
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
  // Rimozione della riga (sincronizzata su foglio e array)
  Logger.log("Rimuovo la riga " + ( i + 1 ) + " dai parametri")
  datiParametri.splice(i,1); // rimozione dall'array
  ctx.sheetParametri.deleteRow(i + 1); // Converte l'indice dell'array i indice del foglio
  return i;
}

