/**
 * sincronizza una riga nell'array con la corrispondente riga nel foglio
 */
function syncParameterRow(sheet, row) {
  const dati = Object.values(row.content);
  sheet.getRange(row.index + 1, 1, 1, dati.length).setValues([dati])
}

/**
 * Funzione orchestratrice principale che gestisce la sequenza rigorosa:
 * 1. Creazione o verifica della riga nel foglio Parametri
 * 2. Sincronizzazione dati anagrafici (Data) e Digest dal Master
 * 3. Generazione Modulo di Iscrizione
 * 4. Generazione URL Modulo di Aggiornamento
 * 5. Generazione Locandina (PDF)
 * @param {string} nomeAttivita - Il nome esatto dell'attività.
 */
function sincronizzaAttivita(ctx) {
  Logger.log("=== INIZIO SINCRONIZZAZIONE: " + ctx.nomeAttivita + " ===");
  // Step 3: Generazione del Modulo di Iscrizione (se non esiste già)
  Logger.log("  Step 1: gestione del modulo di iscrizione")
  if ( generaModuloIscrizione(ctx) ) {
    Logger.log("    Modulo di iscrizione generato con successo.");
  } else {
    Logger.log("    Modulo di iscrizione già esistente.");
  }

  // Step 4: Generazione URL Modulo di Aggiornamento (se non esiste già)

  Logger.log("  Step 2: gestione del modulo per l'inserimento di aggiornamenti")
  if ( generaURLModuloAggiornamento(ctx) ) {
    Logger.log("    URL di aggiornamento generato e salvato nei Parametri.");
  } else {
    Logger.log("    URL di aggiornamento già esistente o saltato.");
  }

  // Step 5: Verifica allineamento
  Logger.log("  Verifica dell'aggiornamento (digest)")
  if ( !verificaDigestAttivita(ctx) ) {
    Logger.log("  Il digest è cambiato, procedo ad aggiornare i parametri e le risorse");

    /** 
     * Aggiorna la data nel dizionario
     * (senza effetti collaterali sul Drive quindi non serve sincronizzazione)
     */
    Logger.log("  Step 3: aggiornamento data (solo nel dizionario dei parametri)");
    ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)] = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DATA)];

    // Step 4: Aggiorna i permessi di editing del form iscrizone (gestisce i cambi di proponente nel Master)
    Logger.log("  Step 4: aggiornamento del modulo di iscrizione");
    if ( ! aggiornaFormIscrizione(ctx) ) {
      Logger.log("    Problemi nell'aggiornamento del modulo di iscrizione");
    }

    // Step 4: Ricrea la locandina
    Logger.log("  Step 5: Generazione della locandina");
    if ( ! generaLocandina(ctx) ) {
      Logger.log("  Errore durante la generazione della locandina.");
    }

    // STEP 4: Sincronizzazione con Google Calendar ---
    // Questa dovrebbe essere la struttura tipica con il controllo dell'output 
    // e delle eccezioni
    Logger.log("    Step 6: Sincronizzazione evento nel Calendario di Google");
    try {
      if (sincronizzaEventoCalendario(ctx)) {
        Logger.log("    Step 6: Evento calendar sincronizzato con successo (ID: " + eventId + ").");
      } else {
        Logger.log("    Step 6: Sincronizzazione calendario saltata o non riuscita.");
      }
    } catch (calErr) {
      Logger.log("    ❌ Errore critico durante la sincronizzazione del calendario: " + calErr.message);
    }

    ctx.conteggioAggiornamenti = ctx.conteggioAggiornamenti + 1;
  } else {
    Logger.log("  Il digest non è cambiato, generazione locandina saltata.");
  }
  // B. Ricalcola il digest dal Master e lo aggiorna su Parametri (COMMIT)
  aggiornaDigest(ctx, ctx.parameterRow.index);

  ctx.conteggioElaborazioni = ctx.conteggioElaborazioni + 1;
  Logger.log("=== FINE SINCRONIZZAZIONE: " + ctx.nomeAttivita + " ===");
}

/**
 * Genera il modulo di iscrizione duplicando il template e collegandolo al foglio risposte.
 * @param {string} nomeAttivita - Il nome esatto dell'attività.
 * @return {string|null} L'URL del modulo o null.
 */
function generaModuloIscrizione(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  // 3. Ricerca delle informazioni per la compilazione delle "Note" nel modulo di iscrizione nel dizionario del Master
  const infoIscrizione = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_INFO_ISCRIZIONE)]
    ? String(ctx.masterRow.content[normalizzaStringa(CONFIG.COL_INFO_ISCRIZIONE)])
    : "";

  // 4. Ricerca dell'email del proponente nel dizionario del Master (colonna "Proposto da")
  const emailProponente = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_PROPONENTE)]
    ? String(ctx.masterRow.content[normalizzaStringa(CONFIG.COL_PROPONENTE)])
    : "";

  // 5. Ricerca della URL del modulo di iscrizione nel dizionario dei Parametri
  const urlIscrizione = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];

  // Se la URL esiste termina (rimanda l'eventuale sincronizzazione delle Note)
  if (urlIscrizione !== "") return null;

  // Se la cella della URL è vuota produci la Modulo e Foglio collegato

  // 6. Individuazione della directory di lavoro
  const rootFolders = DriveApp.getFoldersByName(CONFIG.ROOT_FOLDER);
  if (!rootFolders.hasNext()) {
    throw new Error("La cartella " + CONFIG.ROOT_FOLDER + " non esiste.");
  } // fallisce se ROOT_FOLDER  \ non c'è (fare lo stesso anche sotto)
  var rootFolder = rootFolders.next();

  // 7. Individuazione della cartella dei moduli di iscrizione
  var moduliFolders = rootFolder.getFoldersByName(CONFIG.SUB_MODULI);
  var moduliFolder = moduliFolders.hasNext() ? moduliFolders.next() : rootFolder.createFolder(CONFIG.SUB_MODULI);

  // 8. Individuazione della cartella dei template
  var templateFolder = rootFolder.getFoldersByName(CONFIG.SUB_TEMPLATE).next();

  // 9. Duplicazione del template del Modulo di Iscrizione nella cartella moduli
  var templateFiles = templateFolder.getFilesByName(CONFIG.TEMPLATE_MODULO_ISCRIZIONE);
  if (!templateFiles.hasNext()) {
    throw new Error("Il template " + CONFIG.TEMPLATE_MODULO_ISCRIZIONE + " non esiste.");
  }
  var newFormFile = templateFiles.next().makeCopy("Iscrizione - " + nomeAttivita, moduliFolder);

  // 10. Impostazione del titolo del form
  var form = FormApp.openById(newFormFile.getId());
  form.setTitle("Modulo di iscrizione: " + nomeAttivita);

  // 11. Impostazione del testo di aiuto nella domanda "Note"
  var items = form.getItems();
  for (var k = 0; k < items.length; k++) {
    if (normalizzaStringa(items[k].getTitle()) === "note") {
      if (infoIscrizione !== "") items[k].setHelpText(infoIscrizione);
      break;
    }
  }

  // 12. Creazione del foglio per la raccolta delle risposte
  //     e collocazione nel folder dei moduli di iscrizione
  var responseSpreadsheet = SpreadsheetApp.create(nomeAttivita);
  responseSpreadsheet.getSheets()[0].setName("Iscrizioni");
  DriveApp.getFileById(responseSpreadsheet.getId()).moveTo(moduliFolder);

  // 13. Collegamento del foglio al modulo
  form.setDestination(FormApp.DestinationType.SPREADSHEET, responseSpreadsheet.getId());

  // 9. Scrittura dell'URL nella riga dellarray parametri
  var formUrl = "https://docs.google.com/forms/d/" + form.getId() + "/viewform";
  ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)] = formUrl;

  // Necessario sincronizzare se è stato creato un nuovo modulo di iscrizione
  syncParameterRow(ctx.sheetParametri, ctx.parameterRow);
  Logger.log("Modulo di iscrizione generato per: " + nomeAttivita);
  return formUrl;
}

/**
 * Genera l'URL precompilato per il modulo di aggiornamento dell'attività,
 * partendo direttamente dall'indice di riga nel foglio locale Parametri.
 * 
 * @param {number} parameterRowIndex - L'indice della riga nel foglio Parametri.
 * @return {string|null} L'URL generato o null.
 */
function generaURLModuloAggiornamento(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  const urlAggiornamenti = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_AGGIORNAMENTI)];

  // 3. Se non è vuota termina
  if (urlAggiornamenti !== "") return null;

  // 4. Genera e salva l'URL precompilato nel foglio Parametri
  var urlModuloPrecompilato = CONFIG.BASE_FORM_AGGIORNAMENTI_URL + "?" + CONFIG.ENTRY_ID_AGGIORNAMENTO + "=" + encodeURIComponent(nomeAttivita);
  ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_AGGIORNAMENTI)] = urlModuloPrecompilato;

  // Necessario sincronizzare se è stato creato una nuova URL con precompilazione
  syncParameterRow(ctx.sheetParametri, ctx.parameterRow);

  Logger.log("URL di aggiornamento generato per: " + nomeAttivita);
  return urlModuloPrecompilato;
}

/** 
 * ==========================================
 * VERIFICA ALLINEAMENTO DIGEST (MASTER vs PARAMETRI)
 * ==========================================
 */
function verificaDigestAttivita(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  // Aggiungo il numero di aggiornamenti ai valori della riga del master
  const rowConAggiornamenti = {
    ...ctx.masterRow.content,
    "numeroAggiornamenti": getAggiornamentiPerAttivita(nomeAttivita).length
  };
  // Calcolo del digest attuale e recupero del precedente
  const digestAttuale = calcolaDigestDaStringa(JSON.stringify(Object.values(rowConAggiornamenti)));
  const digestPrecedente = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DIGEST)];

  return (digestAttuale === digestPrecedente);
}

/**
 * Aggiorna i permessi di editor sia sul Google Form di iscrizione che sul Google Sheet
 * delle risposte associato, rimuovendo i permessi ai vecchi proponenti e assegnandoli
 * esclusivamente al proponente letto rigorosamente dalla colonna "proposto_da" del Master.
 */
function aggiornaFormIscrizione(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  const urlIscrizione = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
  // Estrae l'ID del Form dall'URL
  const match = urlIscrizione.match(/\/([^\/]+)\/viewform\/?$/);
  if (!match) {
    throw new Error(`Impossibile estrarre l'ID del form dall'URL fornito: "${urlIscrizione}"`);
  }
  const formId = match[1];

  // Accede al modulo delle iscrizioni
  const fileModuloIscrizione = DriveApp.getFileById(formId);
  // Riemposta i diritti di accesso con 
  //   - il proprietario dello script
  //   - l'utente indicato come proponente, perchè deve poter aprire le iscrizioni
  // Trova gli utenti da mantenere abilitati
  const utenteEsecutore = Session.getActiveUser().getEmail().toLowerCase();
  const proprietarioForm = fileModuloIscrizione.getOwner().getEmail().toLowerCase();
  // Rimuove dalla lista degli editori tutti gli altri
  const editorFormAttuali = fileModuloIscrizione.getEditors();
  for (var i = 0; i < editorFormAttuali.length; i++) {
    const emailEditor = editorFormAttuali[i].getEmail().toLowerCase();
    if (emailEditor !== proprietarioForm && emailEditor !== utenteEsecutore) {
      try {
        fileModuloIscrizione.removeEditor(emailEditor);
        Logger.log("Form - Rimosso permesso di editor precedente a: " + emailEditor);
      } catch (errRem) {
        Logger.log("Form - Impossibile rimuovere i permessi a " + emailEditor + ": " + errRem.message);
      }
    }
  }

  // Legge il Master per trovare il proponente (o la sua email)
  const masterRow = getRowAsDictionaryByName(ctx.sheetMaster, normalizzaStringa(nomeAttivita));
  const referente = masterRow.content[normalizzaStringa(CONFIG.COL_PROPONENTE)];
  const emailReferente = "";
  if (!referente || referente.indexOf('@') === -1) {
    Logger.log("Colonna 'proposto_da' vuota o con email non valida nel foglio Master per l'attività: " + nomeAttivita);
  } else {
    emailReferente = referente;
    fileModuloIscrizione.addEditor(emailReferente);
    Logger.log("Form - Permessi di Editor assegnati a: " + emailReferente);
  }

  // ==========================================
  // 5. GESTIONE PERMESSI GOOGLE SHEET RISPOSTE
  // ==========================================
  const form = FormApp.openById(formId);
  const responseSheetId = form.getDestinationId();
  if (responseSheetId) {
    var sheetFile = DriveApp.getFileById(responseSheetId);
    var proprietarioSheet = sheetFile.getOwner().getEmail().toLowerCase();
    // Rimuove gli editor precedente, meno esecutore e proprietario
    var editorSheetAttuali = sheetFile.getEditors();
    for (var j = 0; j < editorSheetAttuali.length; j++) {
      var emailEditorSheet = editorSheetAttuali[j].getEmail().toLowerCase();
      if (emailEditorSheet !== proprietarioSheet && emailEditorSheet !== utenteEsecutore) {
        try {
          sheetFile.removeEditor(emailEditorSheet);
          Logger.log("Sheet Risposte - Rimosso permesso di editor precedente a: " + emailEditorSheet);
        } catch (errRemSheet) {
          Logger.log("Sheet Risposte - Impossibile rimuovere i permessi a " + emailEditorSheet + ": " + errRemSheet.message);
        }
      }
    }
    // Aggiunge come editor il referente trovato nel master
    if (emailReferente != "" && !emailReferente !== proprietarioSheet && emailReferente !== utenteEsecutore) {
      sheetFile.addEditor(emailReferente);
      Logger.log("Sheet Risposte - Permessi di Editor assegnati al proponente: " + emailReferente);
    }
  } else {
    throw new Error("Nessun Google Sheet di destinazione collegato trovato per il form: " + idModuloIscrizioni);
  }
  // Legge anche le informazioni da inserire come commento alle "Note"
  const infoIscrizione = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_INFO_ISCRIZIONE)];
  // Impostazione del testo di aiuto nella domanda "Note"
  const items = form.getItems();
  const noteItem = items.find(item => normalizzaStringa(item.getTitle()) === normalizzaStringa(CONFIG.TITOLO_NOTE));
  if (noteItem && infoIscrizione !== "") {
    noteItem.setHelpText(infoIscrizione);
  } else {
    throw new Error("Errore compilando il campo \"Note\" del modulo di iscrizione");
  }
  return urlIscrizione;
}

// La generaLocandina in un file dedicato

/**
 * Crea o aggiorna un evento nel Calendario di Google per una specifica attività,
 * basandosi sulla riga del foglio Parametri e sui dati aggiornati del Master.
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @return {string|null} L'ID dell'evento in calendario o null in caso di errore.
 */
function sincronizzaEventoCalendario(ctx) {

  //var parameterRowDictionary = getRowAsDictionary(ctx.sheetParametri, parameterRowIndex);
  var nomeAttivita = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  //var rowMaster = getRowAsDictionaryByName(ctx.sheetMaster, normalizzaStringa(nomeAttivita));

  var titoloEvento = "Escursione: " + nomeAttivita;

  // Chiavi normalizzate basate sui nomi reali del Master
  var descrizioneMaster = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DESCRIZIONE)];
  var luogo = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_LUOGO)] || ""; // con fallback sicuro se serve
  var data = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DATA)];

  // La data deve esistere nel Master e in formato Date
  if (!data) {
    throw new Error("Data mancante nel Master per l'attività '" + nomeAttivita + "'. Impossibile sincronizzare il calendario.");
  }
  if (!(data instanceof Date)) {
    throw new Error("Formato data non valido nel Master per l'attività '" + nomeAttivita);
  }

  // 3. Recupera i link utili dal foglio Parametri tramite getParameterByName
  var urlIscrizione = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
  var urlLocandina = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_LOCANDINA)];

  // 4. Costruisci la descrizione per il calendario
  var descrizioneEvento = descrizioneMaster + "\n\n" +
    "----------------------------------------\n" +
    (urlLocandina ? "📄 Visualizza Locandina: " + urlLocandina + "\n" : "") +
    (urlIscrizione ? "📝 Modulo di Iscrizione: " + urlIscrizione + "\n" : "") +
    "----------------------------------------";

  // 5 Apri il calendario configurato
  const calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  // var calendar=CalendarApp.getDefaultCalendar()
  if (!calendar) {
    Logger.log("Calendario non trovato o non accessibile: " + calendarId);
    return null;
  }

  // 5. Acquisizione evento calendario dal foglio parametri
  const eventId = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_CALENDARIO)];
  let targetEvent = null;
  if ( eventId !== "") {
    try {
      targetEvent = calendar.getEventById(eventId);
    } catch (e) {
      Logger.log("Evento non trovato con ID salvato, ne verrà creato uno nuovo: " + e.message);
    }
  }

  if (targetEvent) {
    // AGGIORNA l'evento esistente
    targetEvent.setTitle(titoloEvento);
    targetEvent.setDescription(descrizioneEvento);
    if (luogo) targetEvent.setLocation(luogo);
    /**
     * Variante per impostare una durata di due ore
     * var DUE_ORE_MS = 2 * 60 * 60 * 1000;
     * targetEvent.setTime(data, new Date(data.getTime() + DUE_ORE_MS));
     */
    targetEvent.setAllDayDate(data);
    Logger.log("Evento calendario aggiornato per: " + nomeAttivita);
    eventoFinal = targetEvent;
  } else {
    // CREA un nuovo evento
    /**
     * var dataFine = new Date(data.getTime() + DUE_ORE_MS);
     *
     * var nuovoEvento = calendar.createEvent(titoloEvento, data, dataFine, {
     * description: descrizioneEvento,
     * location: luogo
     * });
     */
    var nuovoEvento = calendar.createAllDayEvent(titoloEvento, data);
    nuovoEvento.setTitle(titoloEvento);
    nuovoEvento.setDescription(descrizioneEvento);
    if (luogo) nuovoEvento.setLocation(luogo);
    // Salva il nuovo ID nel foglio Parametri sfruttando il setter centralizzato
    ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_CALENDARIO)] = nuovoEvento.getId();

    Logger.log("Nuovo evento calendario creato per: " + nomeAttivita);
    // Necessario sincronizzare perchè è stato creato un nuovo evento in calendario
    syncParameterRow(ctx.sheetParametri, ctx.parameterRow);
  }
  /*
  // 6. Stampa riassuntiva dei dettagli finali dell'evento sul calendario
  if (eventoFinal) {
    Logger.log("========================================");
    Logger.log("📋 DETTAGLI EVENTO NEL CALENDARIO:");
    Logger.log("📌 Titolo: " + eventoFinal.getTitle());
    Logger.log("📅 Inizio: " + eventoFinal.getStartTime());
    Logger.log("📅 Fine:   " + eventoFinal.getEndTime());
    Logger.log("📍 Luogo:  " + eventoFinal.getLocation());
    Logger.log("📝 Descrizione:\n" + eventoFinal.getDescription());
    Logger.log("🆔 ID Evento: " + eventoFinal.getId());
    Logger.log("========================================");

    return eventoFinal.getId();
  }
  */
  return null;
}

/**
 * ==========================================
 * 3. RICALCOLO DIGEST DAL MASTER E SCRITTURA SU PARAMETRI
 * ==========================================
 * Questa funzione realizza il "commit" di un aggiornamento e deve essere 
 * l'ultima nel ramo di aggiornamento
 */ 
function aggiornaDigest(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  // Aggiungo il numero di aggiornamenti ai valori della riga del master
  const rowConAggiornamenti = {
    ...ctx.masterRow.content,
    "numeroAggiornamenti": getAggiornamentiPerAttivita(nomeAttivita).length
  };
  // Calcolo del digest attuale e recupero del precedente
  const digestAttuale = calcolaDigestDaStringa(JSON.stringify(Object.values(rowConAggiornamenti)));
  // Impostazione del nuovo digest nel dizionario dei parametri
  ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DIGEST)] = digestAttuale;
  // Sincronizzazione di commit
  syncParameterRow(ctx.sheetParametri, ctx.parameterRow);
}
