/**
 * Funzione orchestratrice principale che gestisce la sequenza:
 * 1. Creazione o verifica della riga nel foglio Parametri
 * 2. Sincronizzazione dati anagrafici (Data) e Digest dal Master
 * 3. Generazione Modulo di Iscrizione
 * 4. Generazione URL Modulo di Aggiornamento
 * 5. Generazione Locandina (PDF)
 * @param {string} nomeAttivita - Il nome esatto dell'attività.
 */
function sincronizzaAttivita(i, ctx) {
  console.log("  Estraggo la riga del Master come dizionario")
  ctx.masterRow = {
    "content": getRowAsDictionaryFast(ctx.datiMaster, ctx.coordAttivitaMaster, i),
    "index": i
  }
  ctx.nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  // Se il nome dell'attività nel master è indefinito non elabora la riga
  if (!ctx.nomeAttivita) {
    console.log("  Questa riga non ha nome dell'attività: non viene trattata");
    return;
  }
  console.log("  Nome dell'attività: " + ctx.nomeAttivita);
  console.log("  Calcolo o genero la riga corrispondente nei parametri");
  let indiceRigaParametri = ctx.datiParametri.findIndex(row => row[ctx.coordAttivitaParametri.colonna] === ctx.nomeAttivita);
  // Se la riga non esiste la crea con il solo nome dell'attività
  if (indiceRigaParametri === -1) {
    console.log("  ➕ La riga non esiste, quindi la creo");
    const numCols = ctx.datiParametri[ctx.coordAttivitaParametri.riga].length;
    // Costruisce una riga della lunghezza giusta e inserisce il campo relativo al nome dell'attività
    const nuovaRiga = Array.from({ length: numCols }, (_, index) => index === ctx.coordAttivitaParametri.colonna ? ctx.nomeAttivita : "");
    ctx.datiParametri.push(nuovaRiga);
    indiceRigaParametri = ctx.datiParametri.length - 1;
    ctx.conteggioCreazioni = ctx.conteggioCreazioni + 1;
  }
  // Integrazione del contenuto della riga nel contesto: dizionario del contenuto e indice
  ctx.parameterRow = {
    "content": getRowAsDictionaryFast(ctx.datiParametri, ctx.coordAttivitaParametri, indiceRigaParametri),
    "index": indiceRigaParametri
  }
  // Generazione del Modulo di Iscrizione (se non esiste già)
  console.log("  Step 1: gestione del modulo di iscrizione")
  if (generaModuloIscrizione(ctx)) {
    console.log("    Modulo di iscrizione generato con successo.");
  } else {
    console.log("    Modulo di iscrizione già esistente.");
  }

  // Generazione URL Modulo di Aggiornamento (se non esiste già)
  console.log("  Step 2: gestione del modulo per l'inserimento di aggiornamenti")
  if (generaURLModuloAggiornamento(ctx)) {
    console.log("    URL di aggiornamento generato e salvato nei Parametri.");
  } else {
    console.log("    URL di aggiornamento già esistente o saltato.");
  }

  // Step 5: Verifica allineamento
  console.log("  Ricalcola il digest e verifica dell'aggiornamento")
  if (!verificaDigestAttivita(ctx)) {
    console.log("  Il digest è cambiato, procedo ad aggiornare i parametri e le risorse");

    /** 
     * Aggiorna la data nel dizionario della riga locale
     * (senza effetti collaterali sul Drive quindi non serve sincronizzazione con l'array)
     * La data può essere composta di due parti, inizio e fine.
     * Ogni data viene controllata e convertita in un oggetto "Date"
     */
    console.log("  Step 3: aggiornamento data (solo nel dizionario dei parametri)");
    const valoreGrezzo = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DATA)];
    if (valoreGrezzo instanceof Date) {
      if (isNaN(valoreGrezzo.getTime())) {
        throw new Error(`    Oggetto Date non valido nel campo data`);
      }
      ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)] = valoreGrezzo;
      ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)] = null;
    } else {
      const partiData = String(valoreGrezzo ?? "")
        .split(" - ")
        .map((parte) => parte.trim())
        .filter(Boolean);

      if (partiData.length === 2) {
        try {
          const dataInizio = parseDataGgMmAaaa(partiData[0]);
          const dataFine = parseDataGgMmAaaa(partiData[1]);
          if (dataFine < dataInizio) {
            throw new Error("La data di fine è precedente alla data di inizio");
          }
          ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)] = dataInizio;
          ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)] = dataFine;
        } catch (err) {
          throw new Error(
            `Errore nell'intervallo date "${valoreGrezzo}": ${err.message}`
          );
        }
      } else {
        try {
          ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)] = parseDataGgMmAaaa(partiData[0]);
          ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)] = null;
        } catch (err) {
          throw new Error(
            `Errore nella data "${valoreGrezzo}": ${err.message}`
          );
        }
      }
    }

    // Step 4: Aggiorna i permessi di editing del form iscrizione (gestisce i cambi di proponente nel Master)
    console.log("  Step 4: aggiornamento del modulo di iscrizione");
    if (!aggiornaFormIscrizione(ctx)) {
      console.log("    Problemi nell'aggiornamento del modulo di iscrizione");
    }

    // Ricrea la locandina
    console.log("  Step 5: Generazione della locandina");
    if (!generaLocandina(ctx)) {
      console.log("  Errore durante la generazione della locandina.");
    }

    // Sincronizzazione dell'evento nel Google Calendar
    console.log("  Step 6: Sincronizzazione evento nel Calendario di Google");
    try {
      if (sincronizzaEventoCalendario(ctx)) {
        console.log("    Evento calendario sincronizzato con successo");
      } else {
        console.log("    Sincronizzazione calendario saltata o non riuscita");
      }
    } catch (calErr) {
      console.log("    ℹ️ Errore durante la sincronizzazione del calendario: " + calErr.message);
    }

    // Invia al referente il compendio dell'attività, visto che ci sono modifiche o aggiornamenti
    try {
      if (inviaEmailCompendioAttivita(ctx)) {
        console.log("    Mail di compendio inviata");
      } else {
        console.log("    Invio della mail di compendio saltata o non riuscita.");
      }
    } catch (e) {
      console.log("    ℹ️ Errore durante l'invio del compendio: " + e.message);
    }

    ctx.conteggioAggiornamenti = ctx.conteggioAggiornamenti + 1;
  } else {
    console.log("  Il digest non è cambiato: evito l'aggiornamento delle risorse");
  }

  // B. 
  console.log("  COMMIT: copia il dizionario nella riga del foglio");
  //aggiornaDigest(ctx, ctx.parameterRow.index);
  syncParameterRow(ctx.sheetParametri, ctx.parameterRow);

  ctx.conteggioElaborazioni = ctx.conteggioElaborazioni + 1;
  console.log("  ✔️ Contenuti per la gita " + ctx.nomeAttivita + " sincronizzati");
}

/**
 * sincronizza una riga nell'array con la corrispondente riga nel foglio (COMMIT)
 */
function syncParameterRow(sheet, row) {
  const dati = Object.values(row.content);
  sheet.getRange(row.index + 1, 1, 1, dati.length).setValues([dati])
}

/**
 * Prende come parametro una data in formato gg/mm/aaaa e lo trasforma in oggetto "Date" nativo
 * applicando un certo numero di verifiche di ragionevolezza
 * 
 * Imparo qualcosa:
 * Il secondo parametro applica un parametro predefinito e destructuring
 * In pratica 
 * - parseDataGgMmAaaa("15/06/2026") usa il default
 * - parseDataGgMmAaaa("15/06/2026", { maxAnno: 2030 }) usa solo il maxAnno
 * - parseDataGgMmAaaa("15/06/2026", null) fallisce
 */
function parseDataGgMmAaaa(testo, { minAnno = 1900, maxAnno = 2100 } = {}) {
  const testoPulito = String(testo ?? "").trim();
  const match = testoPulito.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!match) {
    throw new Error(`Data "${testoPulito}" non rispetta il formato gg/mm/aaaa`);
  }

  const giorno = Number(match[1]);
  const mese = Number(match[2]);
  const anno = Number(match[3]);

  if (anno < minAnno || anno > maxAnno) {
    throw new Error(`Anno ${anno} fuori dall'intervallo consentito (${minAnno}-${maxAnno}) in "${testoPulito}"`);
  }
  if (mese < 1 || mese > 12) {
    throw new Error(`Mese ${mese} non valido in "${testoPulito}"`);
  }

  const data = new Date(anno, mese - 1, giorno);

  // Impedisce date inesistenti normalizzate da JS (es. 31/02 -> 03/03)
  if (
    isNaN(data.getTime()) ||
    data.getFullYear() !== anno ||
    data.getMonth() !== mese - 1 ||
    data.getDate() !== giorno
  ) {
    throw new Error(`Data di calendario inesistente: "${testoPulito}"`);
  }

  return data;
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
  console.log("Modulo di iscrizione generato per: " + nomeAttivita);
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

  console.log("URL di aggiornamento generato per: " + nomeAttivita);
  return urlModuloPrecompilato;
}

/** 
 * ==========================================
 * VERIFICA ALLINEAMENTO DIGEST (MASTER vs PARAMETRI)
 * ==========================================
 */
function verificaDigestAttivita(ctx) {
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  const digestPrecedente = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DIGEST)];
  // Aggiungo il numero di aggiornamenti ai valori della riga del master
  const rowConAggiornamenti = {
    ...ctx.masterRow.content,
    "numeroAggiornamenti": getAggiornamentiPerAttivita(nomeAttivita).length
  };
  // Calcolo del digest attuale e recupero del precedente
  const digestAttuale = calcolaDigestDaStringa(JSON.stringify(Object.values(rowConAggiornamenti)));
  ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DIGEST)] = digestAttuale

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
        console.log("    Form - Rimosso permesso di editor precedente a: " + emailEditor);
      } catch (errRem) {
        console.log("    Form - Impossibile rimuovere i permessi a " + emailEditor + ": " + errRem.message);
      }
    }
  }

  // Legge il Master per trovare il proponente (o la sua email)
  const masterRow = getRowAsDictionaryByName(ctx.sheetMaster, normalizzaStringa(nomeAttivita));
  const referente = masterRow.content[normalizzaStringa(CONFIG.COL_PROPONENTE)];
  var emailReferente = "";
  // Aggiunge il referente come editor (deve poter aggiungere/modificare domande)
  if (!referente || referente.indexOf('@') === -1) {
    console.log("    Colonna 'proposto_da' vuota o con email non valida nel foglio Master per l'attività: " + nomeAttivita);
  } else {
    emailReferente = referente;
    const user = {
      role: 'writer', // 'writer' per editor, 'reader' per visualizzatore
      type: 'user',
      value: emailReferente
    };
    // Inserisce i permessi senza notificare via email
    Drive.Permissions.insert(user, formId, { sendNotificationEmails: false });
    //    fileModuloIscrizione.addEditor(emailReferente, {sendNotificationEmails: false});
    console.log("    Form - Permessi di Editor assegnati a: " + emailReferente);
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
          console.log("    Sheet Risposte - Rimosso permesso di editor precedente a: " + emailEditorSheet);
        } catch (errRemSheet) {
          console.log("    Sheet Risposte - Impossibile rimuovere i permessi a " + emailEditorSheet + ": " + errRemSheet.message);
        }
      }
    }
    // Aggiunge come editor il referente trovato nel master (deve poter eliminare iscritti o aggiungerne a mano)
    if (emailReferente != "" && !emailReferente !== proprietarioSheet && emailReferente !== utenteEsecutore) {
      const user = {
        role: 'writer', // 'writer' per editor, 'reader' per visualizzatore
        type: 'user',
        value: emailReferente
      };
      // Inserisce i permessi senza notificare via email
      Drive.Permissions.insert(user, responseSheetId, { sendNotificationEmails: false });
      //  sheetFile.addEditor(emailReferente, {sendNotificationEmails: false});

      console.log("    Sheet Risposte - Permessi di Editor assegnati al proponente: " + emailReferente);
    }
  } else {
    throw new Error("    Nessun Google Sheet di destinazione collegato trovato per il form: " + idModuloIscrizioni);
  }
  // Legge anche le informazioni da inserire come commento alle "Note"
  const infoIscrizione = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_INFO_ISCRIZIONE)];
  // Impostazione del testo di aiuto nella domanda "Note"
  const items = form.getItems();
  const noteItem = items.find(item => normalizzaStringa(item.getTitle()) === normalizzaStringa(CONFIG.TITOLO_NOTE));
  if (noteItem && infoIscrizione !== "") {
    noteItem.setHelpText(infoIscrizione);
  } else {
    throw new Error("    Errore compilando il campo \"Note\" del modulo di iscrizione");
  }
  return urlIscrizione;
}

// La generaLocandina in un file dedicato

/**
 * Crea o aggiorna un evento nel Calendario di Google per una specifica attività,
 * basandosi sulla riga del foglio Parametri e sui dati aggiornati del Master.
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @return {true}
 */
function sincronizzaEventoCalendario(ctx) {

  const nomeAttivita = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  // const titoloEvento = "Escursione: " + nomeAttivita;
  const titoloEvento = nomeAttivita;

  // Identifica la categoria di appartemenza indicata nel master
  const rawCategoria = ctx.masterRow && ctx.masterRow.content
    ? ctx.masterRow.content[normalizzaStringa(CONFIG.COL_CATEGORIA)]
    : "";
  const categoria = typeof rawCategoria === "string" ? rawCategoria.trim() : "";
  
  // Se non specificata o altri errori segnala e termina con eccezione
  if (!categoria) {
    const msg = 'Categoria mancante o non valida nel Master per l\'attività: "' + nomeAttivita + '"';
    console.error(msg);
    throw new Error(msg);
  }

  // Cerca nel dizionario delle categoria il nome del calendario associato
  // Se non lo trova, segnala e termina con eccezione
  const calendarId = CALENDARI_CATEGORIA[categoria];
  if (!calendarId) {
    const msg = 'Categoria "' + categoria + '" non presente in CALENDARI_CATEGORIA per l\'attività: "' + nomeAttivita + '"';
    console.error(msg);
    throw new Error(msg);
  }

  // Recupera il calendario della categoria
  // Se non lo trova segnala e termina con eccezione
  const calendar = CalendarApp.getCalendarById(calendarId);
  if (!calendar) {
    const msg = 'Calendario non trovato o non accessibile per la categoria "' + categoria + '"';
    console.error(msg);
    throw new Error(msg);
  }

  // Chiavi normalizzate basate sui nomi reali del Master
  var descrizioneMaster = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DESCRIZIONE)];
  var luogo = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_LUOGO)] || ""; // con fallback sicuro se serve

  const data = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)];
  var dataFine = null;
  // Discrimina l'evento di uno o più giorni. Se l'evento è in più giorni
  // la variabile "dataFine" è definita, ponendola, come chiede Calendar, al giorno
  // successivo rispetto a quello indicato
  if (ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)] !== null) {
    // La data di termine va spostata avanti di un giorno (regola di google calendar)
    dataFine = new Date(
      ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)].getFullYear(),
      ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)].getMonth(),
      ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA2)].getDate() + 1
    );
  }

  // 3. Recupera i link utili dal foglio Parametri tramite getParameterByName
  var urlIscrizione = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
  var urlLocandina = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_LOCANDINA)];

  // Converte gli eventuali a capo del testo principale in <br> HTML
  var descrizioneMasterHtml = (descrizioneMaster || "").toString().replace(/\n/g, "<br>");

  var descrizioneEvento = descrizioneMasterHtml + "<br><br>" +
    "----------------------------------------<br>" +
    (urlLocandina ? '📄 <a href="' + urlLocandina.trim() + '" target="_blank">Visualizza Locandina</a><br>' : "") +
    (urlIscrizione ? '📝 <a href="' + urlIscrizione.trim() + '" target="_blank">Modulo di Iscrizione</a><br>' : "") +
    "----------------------------------------";

  // 5 Apri il calendario configurato
  /*
  const calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  if (!calendar) {
    console.log("      Calendario non trovato o non accessibile: " + CONFIG.CALENDAR_ID);
    throw new Error("Calendario non trovato o non accessibile: " + CONFIG.CALENDAR_ID);
  }
*/

  // 5. Acquisizione evento calendario dal foglio parametri
  const eventId = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_CALENDARIO)];
  let targetEvent = null;
  if (eventId !== "") {
    try {
      targetEvent = calendar.getEventById(eventId);
    } catch (e) {
      console.log("      Evento non trovato con ID salvato, ne verrà creato uno nuovo: " + e.message);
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
    if (dataFine === null) {
      targetEvent.setAllDayDate(data);
    } else {
      targetEvent.setAllDayDates(data, dataFine);
    }
    console.log("    Evento calendario aggiornato per: " + nomeAttivita);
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
    var nuovoEvento;
    if (dataFine === null) {
      nuovoEvento = calendar.createAllDayEvent(titoloEvento, data);
    } else {
      nuovoEvento = calendar.createAllDayEvent(titoloEvento, data, dataFine);
    }
    //    nuovoEvento.setTitle(titoloEvento);
    nuovoEvento.setDescription(descrizioneEvento);
    if (luogo) nuovoEvento.setLocation(luogo);
    // Salva il nuovo ID nel foglio Parametri sfruttando il setter centralizzato
    ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_CALENDARIO)] = nuovoEvento.getId();

    console.log("    Nuovo evento calendario creato per: " + nomeAttivita);
    // Necessario sincronizzare perchè è stato creato un nuovo evento in calendario
    syncParameterRow(ctx.sheetParametri, ctx.parameterRow);
  }
  /*
  // 6. Stampa riassuntiva dei dettagli finali dell'evento sul calendario
  if (eventoFinal) {
    console.log("========================================");
    console.log("📋 DETTAGLI EVENTO NEL CALENDARIO:");
    console.log("📌 Titolo: " + eventoFinal.getTitle());
    console.log("📅 Inizio: " + eventoFinal.getStartTime());
    console.log("📅 Fine:   " + eventoFinal.getEndTime());
    console.log("📍 Luogo:  " + eventoFinal.getLocation());
    console.log("📝 Descrizione:\n" + eventoFinal.getDescription());
    console.log("🆔 ID Evento: " + eventoFinal.getId());
    console.log("========================================");

    return eventoFinal.getId();
  }
  */
  return true;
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

/**
 * Invia un'email di compendio all'utente registrato nella colonna "Proposto da" del Master,
 * riassumendo i parametri dal foglio Parametri e trasformando al volo l'URL del modulo d'iscrizione in modalità edit.
 */
function inviaEmailCompendioAttivita(ctx) {
  console.log("    Invi emeil di compendio per: " + ctx.nomeAttivita);

  const emailReferente = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_PROPONENTE)];
  if (!emailReferente || typeof emailReferente !== 'string' || emailReferente.indexOf('@') === -1) {
    throw new Error("Email del referente non trovata o non valida nella colonna 'Proposto da' per l'attività: " + ctx.nomeAttivita);
  }

  try {
    // 4. Genera dinamicamente la lista HTML dei parametri (il compendio)
    var htmlCompendio = '<table style="width: 100%; border-collapse: collapse; font-size: 13px;">';

    // LOCANDINA
    const urlLocandina = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_LOCANDINA)];
    const linkLocandina = '<a href="' + urlLocandina + '" target="_blank" style="color: #2980b9; text-decoration: underline; font-weight: bold;">La locandina dell\'evento</a>';
    htmlCompendio += '<tr style="border-bottom: 1px solid #ddd;">' +
      '<td style="padding: 8px; font-weight: bold; color: #2c3e50; width: 35%;"> Locandina </td>' +
      '<td style="padding: 8px; color: #555;">' + (linkLocandina !== "" ? linkLocandina : '-') + '</td>' +
      '</tr>';

    // MODULO AGGIORNAMENTI
    const urlAggiornamenti = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_AGGIORNAMENTI)];
    const linkAggiornamenti = '<a href="' + urlAggiornamenti + '" target="_blank" style="color: #2980b9; text-decoration: underline; font-weight: bold;">Il modulo per inviare aggiornamenti</a>';
    htmlCompendio += '<tr style="border-bottom: 1px solid #ddd;">' +
      '<td style="padding: 8px; font-weight: bold; color: #2c3e50; width: 35%;"> Aggiornamenti </td>' +
      '<td style="padding: 8px; color: #555;">' + (linkAggiornamenti !== "" ? linkAggiornamenti : '-') + '</td>' +
      '</tr>';

    // MODULO ISCRIZIONE
    const urlIscrizione = ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
    const urlEdit = urlIscrizione.replace('viewform', 'edit');
    const linkIscrizione = '<a href="' + urlEdit + '" target="_blank" style="color: #2980b9; text-decoration: underline; font-weight: bold;">Il modulo di iscrizione</a>';
    htmlCompendio += '<tr style="border-bottom: 1px solid #ddd;">' +
      '<td style="padding: 8px; font-weight: bold; color: #2c3e50; width: 35%;"> Iscrizione </td>' +
      '<td style="padding: 8px; color: #555;">' + (linkIscrizione !== "" ? linkIscrizione : '-') + '</td>' +
      '</tr>';

    // FOGLIO RISPOSTE ISCRITTI
    const sheetId = FormApp.openByUrl(urlIscrizione).getDestinationId();
    const urlIscritti = `https://docs.google.com/spreadsheets/d/${sheetId}/edit`;
    const linkIscritti = '<a href="' + urlIscritti + '" target="_blank" style="color: #2980b9; text-decoration: underline; font-weight: bold;">Il modulo di iscrizione</a>';
    htmlCompendio += '<tr style="border-bottom: 1px solid #ddd;">' +
      '<td style="padding: 8px; font-weight: bold; color: #2c3e50; width: 35%;"> Iscritti </td>' +
      '<td style="padding: 8px; color: #555;">' + (linkIscritti !== "" ? linkIscritti : '-') + '</td>' +
      '</tr>';

    htmlCompendio += '</table>';
    // 5. Costruisci il template dell'email
    const oggettoEmail = "Compendio e Stato Attività: " + ctx.nomeAttivita;

    const htmlBody = '<div style="font-family: Arial, sans-serif; color: #333; line-height: 1.6; max-width: 600px; margin: 0 auto; border: 1px solid #e0e0e0; border-radius: 6px; overflow: hidden;">' +

      // Intestazione Email
      '<div style="background-color: #2980b9; color: #ffffff; padding: 20px; text-align: center;">' +
      '<h2 style="margin: 0; font-size: 20px;">Compendio Parametri Attività</h2>' +
      '<p style="margin: 5px 0 0 0; font-size: 14px; opacity: 0.9;">' + ctx.nomeAttivita + '</p>' +
      '</div>' +

      // Corpo del messaggio
      '<div style="padding: 20px; background-color: #ffffff;">' +
      '<p>Gentile proponente,</p>' +
      '<p>Di seguito ti riepiloghiamo il compendio aggiornato dei parametri registrati a sistema per la tua escursione:</p>' +

      // Box Compendio Tabellare
      '<div style="background-color: #fcfcfc; border: 1px solid #e8e8e8; border-radius: 4px; padding: 10px; margin: 20px 0;">' +
      htmlCompendio +
      '</div>' +

      '<p style="font-size: 13px; color: #666;">Se riscontri inesattezze o necessiti di variazioni, ti invitiamo a contattare la segreteria o ad aggiornare i dati sul foglio Master.</p>' +
      '</div>' +

      // Piè di pagina
      '<div style="background-color: #f4f6f7; padding: 12px; text-align: center; font-size: 11px; color: #7f8c8d; border-top: 1px solid #e0e0e0;">' +
      'Messaggio generato automaticamente dal sistema di gestione attività.' +
      '</div>' +

      '</div>';

    // 6. Invio dell'email
    MailApp.sendEmail({
      to: emailReferente,
      subject: oggettoEmail,
      htmlBody: htmlBody
    });

    console.log("SUCCESS: Email di compendio inviata a " + emailReferente + " per l'attività '" + ctx.nomeAttivita + "'.");

  } catch (err) {
    console.log("ERRORE durante l'invio dell'email per '" + ctx.nomeAttivita + "': " + err.message);
  }
}