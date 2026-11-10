// ==========================================
// CONFIGURAZIONE E COSTANTI GLOBALI
// ==========================================
// var MASTER_SPREADSHEET_ID = "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8";

var CONFIG = {
  // Nomi di fogli e colonne locali ("Parametri")
  SHEET_PARAMETRI: "Parametri",
  COL_NOME_ATTIVITA: "Nome attività",
  COL_DATA: "Data",
  COL_DIGEST: "Digest",
  COL_ISCRIZIONE: "Iscrizione",
  COL_AGGIORNAMENTI: "Aggiornamenti",
  COL_LOCANDINA: "Locandina",
  COL_PROPONENTE: "Proposto da",
  COL_INFO_ISCRIZIONE: "Info iscrizione",
  COL_DESCRIZIONE: "Descrizione in breve",
  COL_LUOGO: "Catena/Luogo",
  COL_CALENDARIO: "Calendario",
  
  // Id spreadsheet master
  // MASTER_SPREADSHEET_ID: "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8",
  MASTER_SPREADSHEET_ID: "1puJFf48GYcLA_m3367Op7O7nc6ya4AejCZ9d4M9viC8",
  // Nome del foglio nel Master
  MASTER_SHEET_NAME: "Gite",
  MASTER_MAX_PROLOGUE_LINES: 20,
  
  // Nomi delle cartelle in Google Drive
  ROOT_FOLDER: "V_0.3",
  SUB_TEMPLATE: "Template",
  SUB_MODULI: "Moduli",
  SUB_LOCANDINE: "Locandine",
  FOLDER_PDF_ID: "1qPbGrP1tqsIGKt2zw2W9DDQ5cHFVRunp",
  
  // Nomi dei file di template
  TEMPLATE_LOCANDINA: "locandina.html",
  TEMPLATE_HTML_ID: "17v3nylyJcMwRVTLPB3Xh9Xu8kQnBUPkG",
  TEMPLATE_MODULO_ISCRIZIONE: "Iscrizioni",
  
  // Google Form Globale per gli Aggiornamenti
  BASE_FORM_AGGIORNAMENTI_URL: "https://docs.google.com/forms/d/e/1FAIpQLSeoa7w2ZTAnCOQRgHLPSatqPozoUva3nIGCiXhGHVU20bDoUg/viewform",
  ENTRY_ID_AGGIORNAMENTO: "entry.871749403",
  // ID dello Spreadsheet che raccoglie le risposte del form degli aggiornamenti
  // MASTER_RISPOSTE_AGG_ID: "1lil-m7ZfdL0gf3nVDBSAs9nSMafdfog4-xY9OhCqlnw",

  // Calendario
  CALENDAR_ID: "websattn@gmail.com",

  // Modulo di iscrizione
  TITOLO_NOTE: "Note"
};

// ==========================================
// FUNZIONI DI UTILITÀ E SUPPORTO
// ==========================================

/**
 * Calcola l'hash MD5 dei valori di una riga e degli eventuali aggiornamenti associati.
 * @param {Array} rowValues - I valori della riga del Master.
 * @param {Number} [numeroAggiornamenti] - Numero opzionale di aggiornamenti dal foglio centrale.
 * @return {string} L'hash esadecimale MD5.
 */
function calcolaDigestRiga(rowValues, numeroAggiornamenti) {
  var stringaDaHashare = rowValues.join("|");
  
  // Se viene passato il numero di aggiornamenti, lo agganciamo alla stringa
  if (numeroAggiornamenti !== undefined && numeroAggiornamenti !== null) {
    stringaDaHashare += "|Aggiornamenti:" + numeroAggiornamenti;
  }

  var rawHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, 
    stringaDaHashare, 
    Utilities.Charset.UTF_8
  );
  
  var hashHex = "";
  for (var i = 0; i < rawHash.length; i++) {
    var byte = rawHash[i];
    if (byte < 0) byte += 256;
    var byteString = byte.toString(16);
    if (byteString.length == 1) byteString = "0" + byteString;
    hashHex += byteString;
  }
  return hashHex;
}



/**
 * Cerca dinamicamente la riga di intestazione (scansionando le prime righe del foglio 
 * alla ricerca di CONFIG.COL_NOME_ATTIVITA) e restituisce l'indice (1-based) della 
 * colonna richiesta usando la normalizzazione delle stringhe.
 * Se la riga o la colonna non vengono trovate, lancia un errore bloccante.
 * 
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Il foglio in cui cercare.
 * @param {string} nomeColonna - Il nome dell'intestazione da cercare.
 * @return {number} L'indice numerico della colonna (1-based).
 */
function getColumnIndex(sheet, nomeColonna) {
  if (!sheet) {
    throw new Error("Foglio non valido o non specificato durante la ricerca della colonna: " + nomeColonna);
  }

  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) {
    throw new Error("Il foglio '" + sheet.getName() + "' è vuoto.");
  }

  // 1. Ricerca dinamica della riga di intestazione usando CONFIG.COL_NOME_ATTIVITA come ancora
  var headerRowIndex = -1;
  var anchorNorm = normalizzaStringa(CONFIG.COL_NOME_ATTIVITA);

  // Esaminiamo le prime righe del foglio (es. fino a un massimo di 20 righe per efficienza)
  var maxRowsToCheck = Math.min(lastRow, CONFIG.MASTER_MAX_PROLOGUE_LINES);
  var rangeData = sheet.getRange(1, 1, maxRowsToCheck, lastColumn).getValues();

  for (var r = 0; r < rangeData.length; r++) {
    var rowValues = rangeData[r];
    for (var c = 0; c < rowValues.length; c++) {
      if (rowValues[c] && normalizzaStringa(rowValues[c]) === anchorNorm) {
        headerRowIndex = r + 1; // Trovata! (Indice 1-based della riga)
        break;
      }
    }
    if (headerRowIndex !== -1) break;
  }

  if (headerRowIndex === -1) {
    throw new Error("Impossibile trovare la riga di intestazione (ancora '" + CONFIG.COL_NOME_ATTIVITA + "') nel foglio '" + sheet.getName() + "'.");
  }

  // 2. Legge le intestazioni dalla riga esatta individuata
  var headers = sheet.getRange(headerRowIndex, 1, 1, lastColumn).getValues()[0];
  var nomeCercatoNorm = normalizzaStringa(nomeColonna);

  for (var i = 0; i < headers.length; i++) {
    var headerText = headers[i] ? String(headers[i]) : "";
    if (normalizzaStringa(headerText) === nomeCercatoNorm) {
      return i + 1; // Restituisce l'indice 1-based della colonna
    }
  }

  // Se la colonna specifica non esiste in quella riga, blocchiamo con un errore
  throw new Error("Colonna obbligatoria '" + nomeColonna + "' non trovata nella riga di intestazione del foglio '" + sheet.getName() + "'.");
}


/**
 * ==========================================
 * 1. TROVA L'INDICE DELLA RIGA PER UN'ATTIVITÀ
 * ==========================================
 */ 
function trovaIndiceRigaAttivita(sheet, nomeAttivita) {
  var dati = sheet.getDataRange().getValues();
  var headerRowIndex = -1;
  var colIndexAttivita = -1;
  
  // Trova la riga di intestazione
  for (var r = 0; r < dati.length; r++) {
    for (var c = 0; c < dati[r].length; c++) {
      var valNorm = normalizzaStringa(dati[r][c]);
      if (valNorm === "nome_attivita" || valNorm === "attivita") {
        headerRowIndex = r;
        break;
      }
    }
    if (headerRowIndex !== -1) break;
  }
  
  if (headerRowIndex === -1) throw new Error("Intestazione 'nome_attivita' non trovata nel foglio.");
  
  // Trova la colonna del nome attività
  var headers = dati[headerRowIndex];
  for (var c = 0; c < headers.length; c++) {
    if (normalizzaStringa(headers[c]) === "nome_attivita" || normalizzaStringa(headers[c]) === "attivita") {
      colIndexAttivita = c + 1;
      break;
    }
  }
  if (colIndexAttivita === -1) colIndexAttivita = 1;
  
  // Cerca la riga dell'attività
  for (var r = headerRowIndex + 1; r < dati.length; r++) {
    if (normalizzaStringa(dati[r][colIndexAttivita - 1]) === normalizzaStringa(nomeAttivita)) {
      return r + 1; // 1-based index per Google Sheets
    }
  }
  
  return -1; // Non trovata
}
/**
 * Calcola il digest SHA-256 di una stringa in modo ultrarapido usando Base64.
 * 
 * @param {string} inputString - La stringa da convertire in digest.
 * @return {string} L'impronta hash in formato Base64.
 */
function calcolaDigestDaStringa(inputString) {
  var rawHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, 
    inputString, 
    Utilities.Charset.UTF_8
  );
  
  // Converte l'array di byte direttamente in una stringa Base64 pulita e univoca
  return Utilities.base64Encode(rawHash);
}



/**
 * Normalizza una stringa rimuovendo accenti, spazi superflui e portandola in minuscolo
 * per confronti sicuri (es. "Nome attività" -> "nome attivita").
 * @param {string} str 
 * @return {string}
 */
function normalizzaStringa(str) {
  if (!str) return "";
  return String(str)
    .toLowerCase()
    .normalize("NFD") // Scompone i caratteri accentati (es. à -> a + `)
    .replace(/[\u0300-\u036f]/g, "") // Rimuove i segni degli accenti
    .trim()
    .replace(/\s+/g, "_"); // Sostituisce gli spazi (anche multipli) con l'underscore
}

/**
 * Cerca nel foglio la riga in cui la colonna "Nome attività" corrisponde 
 * alla stringa fornita (entrambe normalizzate) e restituisce il dizionario di quella riga.
 * 
 * @param {Sheet} sheet - L'oggetto Google Sheet in cui cercare.
 * @param {string} nomeAttivitaCercata - Il nome dell'attività da trovare.
 * @return {Object|null} Il dizionario della riga trovata, oppure null se non viene trovata.
 */
function getRowAsDictionaryByName(sheet, nomeAttivitaCercata) {
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  
  if (values.length < 2) {
    return null; // Foglio troppo corto per avere intestazioni e dati
  }
  
  // 1. Troviamo la riga delle intestazioni e l'indice della colonna "Nome attività"
  var headerRowIndex = -1;
  var idxNomeAttivita = -1;
  var targetHeader = normalizzaStringa(CONFIG.COL_NOME_ATTIVITA);

  for (var r = 0; r < values.length; r++) {
    var rigaCorrente = values[r];
    for (var c = 0; c < rigaCorrente.length; c++) {
      if (normalizzaStringa(rigaCorrente[c]) === targetHeader) {
        headerRowIndex = r;
        idxNomeAttivita = c;
        break;
      }
    }
    if (headerRowIndex !== -1) break;
  }

  if (headerRowIndex === -1 || idxNomeAttivita === -1) {
    Logger.log("⚠️ Impossibile trovare l'intestazione 'Nome attività' nel foglio.");
    return null;
  }

  // 2. Normalizziamo la stringa che stiamo cercando per il confronto
  var targetValoreNormalizzato = normalizzaStringa(nomeAttivitaCercata);

  // 3. Scorriamo le righe successive all'intestazione per trovare il match
  for (var i = headerRowIndex + 1; i < values.length; i++) {
    var valoreCella = values[i][idxNomeAttivita];
    var valoreNormalizzato = normalizzaStringa(valoreCella);

    if (valoreNormalizzato === targetValoreNormalizzato) {
      // Trovato! Calcoliamo l'indice di riga reale (1-based)
      return {
        index: i + 1,
        content: getRowAsDictionary(sheet, i + 1)
      }
    }
  }

  // 4. Se arriviamo qui, la riga non è stata trovata
  return null;
}

/**
 * Legge una riga specifica di un foglio e restituisce un dizionario (oggetto)
 * che associa l'intestazione della colonna (normalizzata) al valore della cella.
 * 
 * @param {Sheet} sheet - L'oggetto Google Sheet da cui leggere.
 * @param {number} rowIndex - L'indice della riga da estrarre (1-based).
 * @return {Object} Un dizionario chiave-valore { [intestazioneNormalizzata]: valore }.
 */
function getRowAsDictionary(sheet, rowIndex) {
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  
  if (values.length < 2) {
    Logger.log("⚠️ Il foglio è troppo corto per avere intestazioni e dati.");
    return {};
  }
  
  // 1. Troviamo la riga delle intestazioni (la prima riga che contiene "Nome attività" o una riga valida)
  // Se nel tuo progetto hai già una logica standard per trovare l'header, puoi usarla qui.
  // Qui assumiamo che l'intestazione sia sempre la prima riga (indice 0 nell'array).
  var headerRowIndex = 0; 
  
  // Se vuoi mantenere la ricerca dinamica dell'header vista prima, puoi cercarla così:
  for (var r = 0; r < values.length; r++) {
    var hasNomeAttivita = values[r].some(function(cell) {
      return normalizzaStringa(cell) === normalizzaStringa("Nome attività");
    });
    if (hasNomeAttivita) {
      headerRowIndex = r;
      break;
    }
  }

  var headers = values[headerRowIndex];
  
  // Verifichiamo che la riga richiesta esista nell'array
  var arrayIndex = rowIndex - 1;
  if (arrayIndex < 0 || arrayIndex >= values.length) {
    throw new Error("❌ Indice di riga " + rowIndex + " non valido per il foglio '" + sheet.getName() + "'.");
  }
  
  var targetRow = values[arrayIndex];
  var dictionary = {};
  
  // 2. Costruiamo il dizionario mappando intestazione normalizzata -> valore
  for (var c = 0; c < headers.length; c++) {
    var rawHeader = headers[c];
    if (!rawHeader) continue; // Salta colonne senza intestazione
    
    // Normalizziamo l'intestazione usando la funzione già presente nel tuo progetto
    var normalizedHeader = normalizzaStringa(rawHeader);
    
    // Assegniamo il valore corrispondente (pulito da spazi bianchi se è stringa)
    var cellValue = targetRow[c];
    dictionary[normalizedHeader] = (typeof cellValue === "string") ? cellValue.trim() : cellValue;
  }
  
  return dictionary;
}

function ottieniPrefissoData(valoreData) {
  if (!(valoreData instanceof Date) || isNaN(valoreData.getTime())) {
    throw new Error("ERRORE CRITICO: Il campo 'data' non è un oggetto Date valido. Impossibile generare il prefisso temporale per il file.");
  }
  
  var anno = valoreData.getFullYear();
  var mese = ("0" + (valoreData.getMonth() + 1)).slice(-2);
  var giorno = ("0" + valoreData.getDate()).slice(-2);
  
  return "" + anno + mese + giorno;
}

function formattaData(valoreGrezzo) {
  if (valoreGrezzo instanceof Date) {
    var giorno = valoreGrezzo.getDate();
    var mesi = [
      "gennaio", "febbraio", "marzo", "aprile",
      "maggio", "giugno", "luglio", "agosto",
      "settembre", "ottobre", "novembre", "dicembre"
    ];
    var mese = mesi[valoreGrezzo.getMonth()];
    var anno = valoreGrezzo.getFullYear();
    return giorno + " " + mese + " " + anno;
  }
  if (valoreGrezzo !== undefined && valoreGrezzo !== null && String(valoreGrezzo).trim() !== "") {
    Logger.log("AVVISO: Il campo 'data' non è un oggetto Date nativo: " + valoreGrezzo);
    return String(valoreGrezzo).trim();
  }
  return "";
}

function formattaDataOra(valoreGrezzo) {
  if (valoreGrezzo instanceof Date) {
    var giorno = ("0" + valoreGrezzo.getDate()).slice(-2);
    var mese = ("0" + (valoreGrezzo.getMonth() + 1)).slice(-2);
    var anno = valoreGrezzo.getFullYear();
    var ore = ("0" + valoreGrezzo.getHours()).slice(-2);
    var minuti = ("0" + valoreGrezzo.getMinutes()).slice(-2);
    return giorno + "/" + mese + "/" + anno + " alle " + ore + ":" + minuti;
  }
  
  if (valoreGrezzo !== undefined && valoreGrezzo !== null && String(valoreGrezzo).trim() !== "") {
    // Tentativo di parsing nel caso arrivi come stringa ISO o timestamp
    var d = new Date(valoreGrezzo);
    if (!isNaN(d.getTime())) {
      var giorno = ("0" + d.getDate()).slice(-2);
      var mese = ("0" + (d.getMonth() + 1)).slice(-2);
      var anno = d.getFullYear();
      var ore = ("0" + d.getHours()).slice(-2);
      var minuti = ("0" + d.getMinutes()).slice(-2);
      return giorno + "/" + mese + "/" + anno + " alle " + ore + ":" + minuti;
    }
    return String(valoreGrezzo).trim();
  }
  
  return "";
}


/**
 * Invia un'email di compendio all'utente registrato nella colonna "Proposto da" del Master,
 * riassumendo i parametri dal foglio Parametri e trasformando al volo l'URL del modulo d'iscrizione in modalità edit.
 */
function inviaEmailCompendioAttivita(nomeAttivita) {
  if (!nomeAttivita || typeof nomeAttivita !== 'string') {
    Logger.log("ERRORE: Nome attività non valido per l'invio dell'email.");
    return;
  }
  nomeAttivita = nomeAttivita.trim();
  Logger.log("=== AVVIO INVIO EMAIL COMPENDIO PER: " + nomeAttivita + " ===");

  try {
    // 1. Recupera la riga dal foglio Parametri
    var ssParametri = SpreadsheetApp.getActiveSpreadsheet();
    var sheetParametri = ssParametri.getSheetByName(CONFIG.SHEET_PARAMETRI);
    var rowParametri = getRowAsDictionaryByName(sheetParametri, nomeAttivita);
    if (!rowParametri) {
      throw new Error("Attività non trovata nel foglio Parametri: " + nomeAttivita);
    }
    
    // 2. Recupera la riga dal foglio Master per trovare l'email del proponente
    var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
    var sheetMaster = ssMaster.getSheetByName(CONFIG.MASTER_SHEET_NAME);
    var rowMaster = getRowAsDictionaryByName(sheetMaster, nomeAttivita);
    if (!rowMaster) {
      throw new Error("Attività non trovata nel foglio Master: " + nomeAttivita);
    }

    // 3. Cerca la colonna "Proposto da" nel Master
    var emailDestinatario = "";
    for (var key in rowMaster) {
      var keyNorm = normalizzaStringa(key);
      if (keyNorm === "proposto_da" || keyNorm === "proponente") {
        emailDestinatario = rowMaster[key];
        break;
      }
    }

    if (!emailDestinatario || typeof emailDestinatario !== 'string' || emailDestinatario.indexOf('@') === -1) {
      throw new Error("Email del proponente non trovata o non valida nella colonna 'Proposto da' per l'attività: " + nomeAttivita);
    }

    // Helper interno incapsulato per convertire l'URL del form in modalità edit
    var convertiUrlFormInEdit = function(urlForm) {
      if (!urlForm || typeof urlForm !== 'string') return urlForm;
      if (urlForm.indexOf('viewform') !== -1) {
        return urlForm.replace('viewform', 'edit');
      }
      return urlForm;
    };

    // 4. Genera dinamicamente la lista HTML dei parametri (il compendio)
    var htmlCompendio = '<table style="width: 100%; border-collapse: collapse; font-size: 13px;">';
    for (var paramKey in rowParametri) {
      var valoreVisualizzato = rowParametri[paramKey];
      
      // Se la chiave si riferisce al modulo di iscrizione/form, trasformiamo l'URL localmente solo per l'email
      var keyNorm = normalizzaStringa(paramKey);
      if ((keyNorm.indexOf("iscrizione") !== -1 || keyNorm.indexOf("form") !== -1) && 
          typeof valoreVisualizzato === 'string' && valoreVisualizzato.indexOf('viewform') !== -1) {
        
        var urlEdit = convertiUrlFormInEdit(valoreVisualizzato);
        valoreVisualizzato = '<a href="' + urlEdit + '" target="_blank" style="color: #2980b9; text-decoration: underline; font-weight: bold;">Modifica Modulo Iscrizione</a>';
      }

      htmlCompendio += '<tr style="border-bottom: 1px solid #ddd;">' +
                       '<td style="padding: 8px; font-weight: bold; color: #2c3e50; width: 35%;">' + paramKey + '</td>' +
                       '<td style="padding: 8px; color: #555;">' + (valoreVisualizzato !== "" ? valoreVisualizzato : '-') + '</td>' +
                       '</tr>';
    }
    htmlCompendio += '</table>';

    // 5. Costruisci il template dell'email
    var oggettoEmail = "Compendio e Stato Attività: " + nomeAttivita;
    
    var htmlBody = '<div style="font-family: Arial, sans-serif; color: #333; line-height: 1.6; max-width: 600px; margin: 0 auto; border: 1px solid #e0e0e0; border-radius: 6px; overflow: hidden;">' +
      
      // Intestazione Email
      '<div style="background-color: #2980b9; color: #ffffff; padding: 20px; text-align: center;">' +
        '<h2 style="margin: 0; font-size: 20px;">Compendio Parametri Attività</h2>' +
        '<p style="margin: 5px 0 0 0; font-size: 14px; opacity: 0.9;">' + nomeAttivita + '</p>' +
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
      to: emailDestinatario,
      subject: oggettoEmail,
      htmlBody: htmlBody
    });

    Logger.log("SUCCESS: Email di compendio inviata a " + emailDestinatario + " per l'attività '" + nomeAttivita + "'.");

  } catch (err) {
    Logger.log("ERRORE durante l'invio dell'email per '" + nomeAttivita + "': " + err.message);
  }
}

/**
* =============================================
*  FINE FUNZIONI DI UTILITA' GENERICHE
* =============================================
*/

// ==========================================
// ORCHESTRATORE PRINCIPALE
// ==========================================



// ==========================================
// GENERATORI DI RISORSE (Moduli e PDF)
// ==========================================

/**
 * Genera la locandina in PDF per una specifica attività, unendo i dati Master e Parametri,
 * integrando la telescrivente degli aggiornamenti e la gestione automatica dei blocchi visibili/nascosti.
 * 
 * @param {string} nomeAttivita - Il nome dell'attività da processare.
 * @return {string|null} L'URL del file PDF generato su Google Drive.
 */


/**
 * ========================================================
 *  FUNZIONI SPECIFICHE PER LA GENERAZIONE DELLA LOCANDINA
 * ========================================================
 */

/** 
 * ==========================================
 * 1. GENERAZIONE SEZIONE AGGIORNAMENTI (Telescrivente)
 * ==========================================
 */
function compilaSezioneAggiornamenti(nomeAttivita) {
  var listaAggiornamenti = getAggiornamentiPerAttivita(nomeAttivita);
  if (!listaAggiornamenti || listaAggiornamenti.length === 0) return "";
  
  var html = '<div style="margin-top: 20px; border: 2px solid #2980b9; padding: 12px; background-color: #fcfcfc; font-family: monospace; border-radius: 6px;">';
  html += '<div style="font-weight: bold; font-size: 13px; text-transform: uppercase; border-bottom: 2px solid #2980b9; padding-bottom: 6px; margin-bottom: 8px; letter-spacing: 1px; color: #2980b9;">>>> AGGIORNAMENTI & VARIAZIONI ESCURSIONE >>></div>';
  
  for (var a = 0; a < listaAggiornamenti.length; a++) {
    var agg = listaAggiornamenti[a];
    html += '<div style="padding: 6px 0; ' + (a > 0 ? 'border-top: 1px dashed #ccc;' : '') + '">';
    html += '<span style="background: #2980b9; color: #fff; padding: 2px 6px; font-size: 11px; font-weight: bold; margin-right: 10px; border-radius: 3px;">' + agg.data + '</span>';
    html += '<span style="font-size: 12px; color: #2c3e50;">' + agg.testo + '</span>';
    html += '</div>';
  }
  html += '</div>';
  return html;
}

/**
 * ==========================================
 * 2. SCRITTURA URL LOCANDINA
 * ==========================================
 */ 
function scriviUrlLocandina(sheetParametri, targetRowIndex, pdfUrl) {
  var headers = sheetParametri.getRange(1, 1, 1, sheetParametri.getLastColumn()).getValues()[0];
  var colIndexLocandina = -1;
  
  for (var c = 0; c < headers.length; c++) {
    if (normalizzaStringa(headers[c]) === "locandina") {
      colIndexLocandina = c + 1;
      break;
    }
  }
  
  if (colIndexLocandina !== -1) {
    sheetParametri.getRange(targetRowIndex, colIndexLocandina).setValue(pdfUrl);
  }
}


/**
 * Recupera tutti gli aggiornamenti dal foglio esterno delle risposte per una specifica attività.
 * @param {string} nomeAttivita - Il nome dell'attività da cercare.
 * @return {Array<Object>} Lista di oggetti con data e testo dell'aggiornamento.
 */
function getAggiornamentiPerAttivita(nomeAttivita) {
  var aggiornamenti = [];
  
  if (!nomeAttivita || typeof nomeAttivita !== 'string') {
    Logger.log("Nome attività non valido passato a getAggiornamentiPerAttivita.");
    return aggiornamenti;
  }
  nomeAttivita = nomeAttivita.trim();

  try {
    // Apre lo spreadsheet attivo corrente e seleziona il foglio locale degli aggiornamenti
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName("Aggiornamenti");

    if (!sheet) {
      Logger.log("    ERRORE: La scheda 'Risposte' non è stata trovata nel file delle risposte.");
      return aggiornamenti;
    }
    
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      Logger.log("    Il foglio delle risposte è vuoto o contiene solo l'intestazione.");
      return aggiornamenti;
    }
    
    var headers = data[0];
    var idxTimestamp = headers.indexOf("Informazioni cronologiche");
    var idxNome = headers.indexOf("Nome attività");
    var idxAggiornamento = headers.indexOf("Aggiornamento");
    
    if (idxNome === -1 || idxAggiornamento === -1) {
      Logger.log("    ERRORE: Colonne 'Nome attività' o 'Aggiornamento' non trovate nel foglio risposte.");
      return aggiornamenti;
    }
    
    // Scandisce le righe partendo dalla seconda (dopo l'header)
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var attivitaRow = row[idxNome] ? String(row[idxNome]).trim() : "";
      
      if (attivitaRow === nomeAttivita) {
        var rawTimestamp = idxTimestamp !== -1 ? row[idxTimestamp] : new Date();
        var dateObj = (rawTimestamp instanceof Date) ? rawTimestamp : new Date(rawTimestamp);
        var dataFormattata = !isNaN(dateObj.getTime()) 
          ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") 
          : "Data non disponibile";
          
        var testoAgg = row[idxAggiornamento] ? String(row[idxAggiornamento]).trim() : "";
        
        if (testoAgg !== "") {
          aggiornamenti.push({
            data: dataFormattata,
            testo: testoAgg
          });
        }
      }
    }
    
    Logger.log("    Trovati " + aggiornamenti.length + " aggiornamenti per l'attività: " + nomeAttivita);
    
  } catch (err) {
    Logger.log("    Errore durante la lettura degli aggiornamenti: " + err.toString());
  }
  
  return aggiornamenti;
}


// ==========================================
// FUNZIONI DI TEST
// ==========================================

 //var attivitaDaTestare = "Malga Primaluna di Sopra";
 var indiceDaTestare = 22;
 // var indiceDaTestare = 21;
// var attivitaDaTestare = "Escursione lungo il trodo delle Malghe";
// var attivitaDaTestare = "Colle Largo - Breitbichl";
// var attivitaDaTestare = "Tramonto e tortel sul Roen";
// var attivitaDaTestare = "Croda Rossa Rote Wand";

function testSincronizza() {
  sincronizzaAttivita(indiceDaTestare);
  Logger.log("=== TEST SINCRONIZZAZIONE COMPLETATO ===");
}

/**
 * Funzione di test per la verifica del digest per 
 * l'attività specificata nella variabile globale.
 */
function testVerificaDigestAttivita() {
  // Verifica che la variabile globale sia definita
  if (typeof attivitaDaTestare === 'undefined' || !attivitaDaTestare) {
    Logger.log("ERRORE: La variabile globale 'attivitaDaTestare' non è definita o è vuota.");
    return;
  }
  
  Logger.log("==========================================");
  Logger.log("INIZIO TEST PER ATTIVITÀ: " + attivitaDaTestare);
  Logger.log("==========================================");
  
  // 2. Verifichiamo subito lo stato dell'allineamento tramite la funzione dedicata
  var isAllineato = verificaDigestAttivita(attivitaDaTestare);
  
  if (isAllineato) {
    Logger.log("ESITO VERIFICA DIGEST: OK (Master e Parametri perfettamente sincronizzati).");
  } else {
    Logger.log("ESITO VERIFICA DIGEST: ATTENZIONE (Il digest non corrisponde o c'è un disallineamento).");
  }
  
  Logger.log("==========================================");
  Logger.log("TEST COMPLETATO");
  Logger.log("==========================================");
}

function testGeneraLocandinaPerAttivita() {
  var esito = generaLocandina(attivitaDaTestare);
  Logger.log("Test Locandina - Esito: " + esito);
}

function testGeneraModuloPerNome() {
  var nomeAttivitaDaTestare = "Malga Primaluna di Sopra";
  var url = generaModuloIscrizione(nomeAttivitaDaTestare);
  Logger.log("Test Modulo - URL: " + url);
}

function testGeneraURLAggiornamentoMalga() {
  var nomeAttivitaDaTestare = "Malga Primaluna di Sopra";
  var url = generaURLModuloAggiornamento(nomeAttivitaDaTestare);
  Logger.log("Test URL Aggiornamento - URL: " + url);
}

/**
 * Funzione di test per verificare l'invio dell'email di compendio 
 * per l'attività specificata nella variabile globale 'attivitaDaTestare'.
 */
function testInviaEmailCompendio() {
  // Verifica che la variabile globale sia definita
  if (typeof attivitaDaTestare === 'undefined' || !attivitaDaTestare) {
    Logger.log("ERRORE: La variabile globale 'attivitaDaTestare' non è definita o è vuota.");
    return;
  }
  
  Logger.log("==========================================");
  Logger.log("INIZIO TEST INVIO EMAIL COMPENDIO PER: " + attivitaDaTestare);
  Logger.log("==========================================");
  
  // Eseguiamo la funzione di invio email
  inviaEmailCompendioAttivita(attivitaDaTestare);
  
  Logger.log("==========================================");
  Logger.log("TEST EMAIL COMPLETATO");
  Logger.log("==========================================");
}

/**
 * Funzione di test per verificare l'aggiornamento e la pulizia dei permessi 
 * del Form di iscrizione e del foglio risposte per l'attività specificata 
 * nella variabile globale 'attivitaDaTestare'.
 */
function testAggiornaPermessiFormIscrizione() {
  // Verifica che la variabile globale sia definita
  if (typeof attivitaDaTestare === 'undefined' || !attivitaDaTestare) {
    Logger.log("ERRORE: La variabile globale 'attivitaDaTestare' non è definita o è vuota.");
    return;
  }
  
  Logger.log("==========================================");
  Logger.log("INIZIO TEST AGGIORNAMENTO PERMESSI PER: " + attivitaDaTestare);
  Logger.log("==========================================");
  
  // Eseguiamo la funzione di aggiornamento permessi
  aggiornaFormIscrizione(attivitaDaTestare);
  
  Logger.log("==========================================");
  Logger.log("TEST PERMESSI COMPLETATO");
  Logger.log("==========================================");
}



/**
 * Funzione di test per verificare:
 * 1. L'apertura corretta del contesto con le tre handle dei fogli.
 * 2. Lo stato attuale del marker salvato (PropertiesService).
 * 3. L'esecuzione controllata di un mini-batch di prova.
 */
function testGeneraContesto() {
  Logger.log("🧪 === INIZIO TEST GENERAZIONE CONTESTO ===");
  
  // 1. Test creazione Contesto
  var ctx;
  try {
    ctx = generaContesto();
    Logger.log("✅ Contesto creato con successo!");
    Logger.log("   - Master: '" + ctx.sheetMaster.getName() + "'");
    Logger.log("   - Parametri: '" + ctx.sheetParametri.getName() + "'");
    Logger.log("   - Aggiornamenti: '" + ctx.sheetAggiornamenti.getName() + "'");
  } catch (err) {
    Logger.log("❌ ERRORE CRITICO NEL CONTESTO: " + err.message);
    return;
  }
  Logger.log("🧪 === FINE TEST ===");
}
