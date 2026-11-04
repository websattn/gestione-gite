// ==========================================
// CONFIGURAZIONE E COSTANTI GLOBALI
// ==========================================
var MASTER_SPREADSHEET_ID = "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8";

var CONFIG = {
  // Nomi di fogli e colonne locali ("Parametri")
  SHEET_PARAMETRI: "Parametri",
  COL_NOME_ATTIVITA: "Nome attività",
  COL_DATA: "Data",
  COL_DIGEST: "Digest",
  COL_ISCRIZIONE: "Iscrizione",
  COL_AGGIORNAMENTI: "Aggiornamenti",
  COL_LOCANDINA: "Locandina",
  
  // Id spreadsheet master
  MASTER_SPREADSHEET_ID: "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8",
  // Nome del foglio nel Master
  MASTER_SHEET_NAME: "Gite domenica",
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
  MASTER_RISPOSTE_AGG_ID: "1lil-m7ZfdL0gf3nVDBSAs9nSMafdfog4-xY9OhCqlnw",

  // Calendario
  CALENDAR_ID: "websattn@gmail.com"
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
function calcolaHashRiga(rowValues, numeroAggiornamenti) {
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
 * Trova o crea una riga nel foglio locale "Parametri" basandosi sul "Nome attività".
 * Utilizza trovaIndiceRigaAttivita sia per la ricerca locale che per il recupero dati dal Master,
 * applicando rigorosamente la normalizzazione.
 * 
 * @param {string} nomeAttivita - Il nome dell'attività da cercare o creare.
 * @param {boolean} createIfMissing - Se true, crea la riga se non viene trovata.
 * @return {number|null} L'indice di riga (1-based) nel foglio Parametri o null.
 */
function getOrCreatelocalRow(nomeAttivita, createIfMissing) {
  if (!nomeAttivita || String(nomeAttivita).trim() === "") return null;
  
  var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!sheet) {
    throw new Error("Foglio locale '" + CONFIG.SHEET_PARAMETRI + "' non trovato.");
  }

  // Normalizziamo subito il nome in ingresso
  var nomeNormalizzato = normalizzaStringa(nomeAttivita);

  // 1. Cerca se l'attività esiste già nel foglio locale usando il nome normalizzato
  var localRowIndex = trovaIndiceRigaAttivita(sheet, nomeNormalizzato);
  if (localRowIndex !== -1) {
    return localRowIndex; // Trovata! Restituisce l'indice locale
  }
  
  // 2. Se non esiste e non è permesso crearla, restituisce null
  if (!createIfMissing) {
    return null;
  }
  
  // 3. Creazione della nuova riga nel foglio locale dei Parametri
  var nomeAttivitaCol = getColumnIndex(sheet, CONFIG.COL_NOME_ATTIVITA);
  var lastRow = sheet.getLastRow();
  var newRow = lastRow + 1;
  
  sheet.getRange(newRow, nomeAttivitaCol).setValue(String(nomeAttivita).trim());
  
  // 4. Popolamento iniziale leggendo dal Master (in sola lettura)
  try {
    var masterSpreadsheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
    var dataSheet = masterSpreadsheet.getSheetByName(CONFIG.MASTER_SHEET_NAME) || masterSpreadsheet.getSheets()[0];
    
    // Trova la riga corrispondente nel Master senza modificarlo (usando sempre il nome normalizzato)
    var masterRowIndex = trovaIndiceRigaAttivita(dataSheet, nomeNormalizzato);
    
    if (masterRowIndex !== -1) {
      var colDataName = CONFIG.COL_DATA || "Data";
      var masterColDataIdx = getColumnIndex(dataSheet, colDataName);
      var dataValore = dataSheet.getRange(masterRowIndex, masterColDataIdx).getValue();
      
      // Imposta la data nel foglio locale sfruttando il setter
      setParameterByName(newRow, colDataName, dataValore);
      Logger.log("Data iniziale letta dal Master e impostata per l'attività: " + nomeNormalizzato);
    } else {
      Logger.log("Attenzione: l'attività '" + nomeNormalizzato + "' non è stata trovata nel Master durante la creazione locale.");
    }
  } catch (e) {
    Logger.log("Errore durante la lettura in sola lettura dal Master per '" + nomeNormalizzato + "': " + e.message);
  }
  
  Logger.log("Creata nuova riga nel foglio Parametri per l'attività '" + nomeNormalizzato + "' alla riga " + newRow);
  return newRow;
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
  var anchorNorm = normalizzaStringa(CONFIG.COL_NOME_ATTIVITA || "Nome attività");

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
 * Legge il valore di una specifica colonna nel foglio Parametri per una data riga,
 * cercando la colonna dinamicamente tramite il suo nome (intestazione).
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @param {string} columnName - Il nome dell'intestazione della colonna da leggere.
 * @return {*} Il valore della cella o null in caso di errore.
 */
function getParameterByName(localRowIndex, columnName) {
  if (!localRowIndex || localRowIndex < 2 || !columnName) return null;

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!sheet) return null;

  var colIndex = getColumnIndex(sheet, columnName);
  if (!colIndex) return null;

  return sheet.getRange(localRowIndex, colIndex).getValue();
}

/**
 * Scrive un valore in una specifica colonna nel foglio Parametri per una data riga,
 * individuando la colonna dinamicamente tramite il suo nome (intestazione).
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @param {string} columnName - Il nome dell'intestazione della colonna in cui scrivere.
 * @param {*} value - Il valore da impostare nella cella.
 */
function setParameterByName(localRowIndex, columnName, value) {
  if (!localRowIndex || localRowIndex < 2 || !columnName) return;

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!sheet) return;

  var colIndex = getColumnIndex(sheet, columnName);
  if (!colIndex) return;

  sheet.getRange(localRowIndex, colIndex).setValue(value);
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
 * ==========================================
 * VERIFICA ALLINEAMENTO DIGEST (MASTER vs PARAMETRI)
 * ==========================================
 */
function verificaDigestAttivita(nomeAttivita) {
  if (!nomeAttivita || typeof nomeAttivita !== 'string') {
    return false;
  }
  nomeAttivita = nomeAttivita.trim();

  // 1. Apertura dei fogli
  var ssParametri = SpreadsheetApp.getActiveSpreadsheet();
  var sheetParametri = ssParametri.getSheetByName(CONFIG.SHEET_PARAMETRI);
  
  var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
  var sheetMaster = ssMaster.getSheetByName(CONFIG.MASTER_SHEET_NAME);

  // 2. Ricerca degli indici di riga tramite la funzione dedicata
  var rigaMasterIndex = trovaIndiceRigaAttivita(sheetMaster, nomeAttivita);
  var rigaParametriIndex = trovaIndiceRigaAttivita(sheetParametri, nomeAttivita);

  if (rigaMasterIndex === -1 || rigaParametriIndex === -1) {
    Logger.log("ATTENZIONE: Attività '" + nomeAttivita + "' non trovata in uno dei due fogli.");
    return false;
  }

  // 3. Calcolo dell'hash attuale dalla riga del Master
  var rowValuesMaster = sheetMaster.getRange(rigaMasterIndex, 1, 1, sheetMaster.getLastColumn()).getValues()[0];
  var numAggiornamenti = contaAggiornamentiAttivita(nomeAttivita);
  var hashAttuale = calcolaHashRiga(rowValuesMaster, numAggiornamenti);

  // 4. Individuazione della colonna "Digest" nel foglio Parametri e lettura del valore salvato
  var headersParametri = sheetParametri.getRange(1, 1, 1, sheetParametri.getLastColumn()).getValues()[0];
  var colIndexDigest = -1;
  
  for (var c = 0; c < headersParametri.length; c++) {
    if (normalizzaStringa(headersParametri[c]) === "digest") {
      colIndexDigest = c + 1;
      break;
    }
  }

  if (colIndexDigest === -1) {
    Logger.log("ATTENZIONE: Colonna 'Digest' non trovata nel foglio Parametri.");
    return false;
  }

  var hashMemorizzato = sheetParametri.getRange(rigaParametriIndex, colIndexDigest).getValue();

  // 5. Confronto e restituzione dell'esito (true se uguali, false se modificati)
  return String(hashAttuale).trim() === String(hashMemorizzato).trim();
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
 * Legge un foglio trovando dinamicamente la riga di intestazione (cercando "Nome attività")
 * e restituisce la riga dell'attività richiesta sotto forma di dizionario con chiavi normalizzate.
 * 
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Il foglio Google Sheets da cui leggere.
 * @param {string} nomeAttivita - Il nome esatto dell'attività da cercare.
 * @return {Object|null} Un oggetto chiave-valore con i dati della riga o null se non trovata.
 */
function getRowAsDictionary(sheet, nomeAttivita) {
  var range = sheet.getDataRange();
  var values = range.getValues();
  if (values.length === 0) return null;
  
  // Helper locale per normalizzare le stringhe
  // DOPPIONE DELLA FUNZIONE DI UTILITA' normalizzaStringa(str) (ma leggermente più furba) 
  var normalizzaChiaveLocale = function(testo) {
    if (!testo) return "";
    return String(testo)
      .trim()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/_+/g, "_")
      .replace(/^_+|_+$/g, "");
  };
  
  var headerRowIndex = -1;
  var headersNorm = [];
  var colNomeIndex = -1;
  
  // 1. Cerchiamo la riga di intestazione scandendo le prime righe (es. fino alla riga 10)
  // finché non troviamo una cella che corrisponde a "nome_attivita"
  var maxRigheControllo = Math.min(values.length, 10);
  for (var r = 0; r < maxRigheControllo; r++) {
    var rowValues = values[r];
    var tempNorm = rowValues.map(function(h) { return normalizzaChiaveLocale(h); });
    var index = tempNorm.indexOf("nome_attivita");
    
    if (index !== -1) {
      headerRowIndex = r;
      headersNorm = tempNorm;
      colNomeIndex = index;
      break;
    }
  }
  
  // Se non abbiamo trovato una riga di intestazione valida, usiamo la prima riga come fallback
  if (headerRowIndex === -1) {
    headerRowIndex = 0;
    headersNorm = values[0].map(function(h) { return normalizzaChiaveLocale(h); });
    colNomeIndex = headersNorm.indexOf("nome_attivita");
    if (colNomeIndex === -1) colNomeIndex = 1; // Fallback di sicurezza alla seconda colonna
  }
  
  var headers = values[headerRowIndex];
  var nomeTarget = String(nomeAttivita || "").trim();
  
  // 2. Partiamo a cercare l'attività subito sotto la riga di intestazione trovata
  for (var i = headerRowIndex + 1; i < values.length; i++) {
    var row = values[i];
    var nomeCorrente = String(row[colNomeIndex] || "").trim();
    
    if (nomeCorrente === nomeTarget) {
      var dizionario = {};
      for (var j = 0; j < headers.length; j++) {
        var chiavePulita = headersNorm[j];
        // Salviamo la chiave solo se è valida e non è una colonna vuota
        if (chiavePulita && headers[j] !== "") {
          dizionario[chiavePulita] = row[j];
        }
      }
      return dizionario;
    }
  }
  
  return null;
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
 * Unisce i dizionari del Master e dei Parametri, sostituisce i tag nel template HTML 
 * e gestisce la visibilità dei blocchi rimuovendo la classe 'hidden' dove il dato è presente.
 * 
 * @param {string} htmlContent - Il testo HTML grezzo letto dal template.
 * @param {Object} rowMaster - Dizionario con i dati provenienti dal foglio Master.
 * @param {Object} rowParametri - Dizionario con i dati provenienti dal foglio Parametri.
 * @return {string} Il codice HTML popolato e ripulito.
 */
function applicaDizionarioAutomatico(htmlContent, rowMaster, rowParametri) {
  // 1. Uniamo i dizionari di dati
  var datiTotali = {};
  if (rowMaster) {
    for (var k in rowMaster) { if (rowMaster.hasOwnProperty(k)) datiTotali[k] = rowMaster[k]; }
  }
  if (rowParametri) {
    for (var k in rowParametri) { if (rowParametri.hasOwnProperty(k)) datiTotali[k] = rowParametri[k]; }
  }

  Logger.log("=== INIZIO APPLICAZIONE DIZIONARIO ===");

  // 2. Iterazione principale per la sostituzione e sblocco
  for (var colonna in datiTotali) {
    if (datiTotali.hasOwnProperty(colonna)) {
      // Le chiavi sono già normalizzate alla fonte
      var chiaveNorm = colonna;
      var valoreGrezzo = datiTotali[colonna];
      
      // Gestione mirata dei formati data / data-ora o logica standard
      var valoreFinal = "";
      if (chiaveNorm === "data") {
        valoreFinal = formattaData(valoreGrezzo);
      } else if (chiaveNorm === "apertura_soci_trento" || chiaveNorm === "apertura_tutti_soci") {
        valoreFinal = formattaDataOra(valoreGrezzo);
      } else {
        var haValore = valoreGrezzo !== undefined && valoreGrezzo !== null && String(valoreGrezzo).trim() !== "";
        valoreFinal = haValore ? String(valoreGrezzo).trim() : "";
      }
      
      var tagName1 = "{{" + chiaveNorm + "}}";
      var tagName2 = "{{ " + chiaveNorm + " }}";
      
      // Se il campo ha un valore, rimuoviamo in modo sicuro la classe 'hidden' dal div circostante
      if (valoreFinal !== "") {
        var patternDivSicuro = new RegExp("(<div\\b[^>]*class=['\"][^'\"]*\\bhidden\\b[^'\"]*['\"][^>]*)>([^<]*(?:<(?!\\/div\\b)[^<]*)*?" + 
          tagName1.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&') + "(?:[^<]*(?:<(?!\\/div\\b)[^<]*)*?)*)<\\/div>", "gi");
          
        if (patternDivSicuro.test(htmlContent)) {
        // Logger.log("Sblocco sicuro DIV per la chiave: " + chiaveNorm);
          
          htmlContent = htmlContent.replace(patternDivSicuro, function(match, attrApertura, contenutoInterno) {
            var attrPuliti = attrApertura.replace(/\bhidden\b/g, "").replace(/\s+/g, " ");
            return "<div" + attrPuliti + ">" + contenutoInterno + "</div>";
          });
        }
      }
      
      // Sostituzione pulita del tag con il valore specifico di questa colonna
      htmlContent = htmlContent.replace(new RegExp(tagName1.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valoreFinal);
      htmlContent = htmlContent.replace(new RegExp(tagName2.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valoreFinal);
    }
  }
  
  // Pulizia finale di eventuali tag orfani
  htmlContent = htmlContent.replace(/\{\{\s*[a-z0-9_]+\s*\}\}/gi, "");
  
  Logger.log("=== FINE APPLICAZIONE DIZIONARIO ===");
  return htmlContent;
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
    var rowParametri = getRowAsDictionary(sheetParametri, nomeAttivita);
    if (!rowParametri) {
      throw new Error("Attività non trovata nel foglio Parametri: " + nomeAttivita);
    }
    
    // 2. Recupera la riga dal foglio Master per trovare l'email del proponente
    var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
    var sheetMaster = ssMaster.getSheetByName(CONFIG.MASTER_SHEET_NAME);
    var rowMaster = getRowAsDictionary(sheetMaster, nomeAttivita);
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
 * Conta il numero di aggiornamenti per una specifica attività leggendo 
 * direttamente dal Google Sheet centralizzato delle risposte (CONFIG.MASTER_RISPOSTE_AGG_ID).
 * Supporta in modo flessibile sia la chiamata diretta con il nome attività 
 * sia la firma precedente con i parametri locali.
 */
function contaAggiornamentiAttivita(param1, param2, param3) {
  // Gestisce la compatibilità con eventuali firme precedenti (scriptSheet, localRowIndex, nomeAttivita) 
  // o una chiamata diretta (nomeAttivita)
  var nomeAttivita = "";
  if (typeof param1 === 'string' && !param3) {
    nomeAttivita = param1;
  } else if (param3) {
    nomeAttivita = param3;
  }

  if (!nomeAttivita || typeof nomeAttivita !== 'string') return 0;
  nomeAttivita = nomeAttivita.trim();

  try {
    if (!CONFIG.MASTER_RISPOSTE_AGG_ID) {
      Logger.log("ERRORE: CONFIG.MASTER_RISPOSTE_AGG_ID non è definito nelle configurazioni.");
      return 0;
    }

    // 1. Apre direttamente il Google Sheet centralizzato delle risposte
    var ss = SpreadsheetApp.openById(CONFIG.MASTER_RISPOSTE_AGG_ID);
    var sheet = ss.getSheets()[0]; // Il foglio delle risposte del form
    var data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) return 0; // Solo intestazione o foglio vuoto

    // 2. Trova l'indice della colonna "Nome attività" tra le intestazioni
    var headers = data[0];
    var nomeAttivitaIdx = -1;
    
    for (var i = 0; i < headers.length; i++) {
      if (normalizzaStringa(headers[i]) === "nome_attivita") {
        nomeAttivitaIdx = i;
        break;
      }
    }

    if (nomeAttivitaIdx === -1) {
      Logger.log("Colonna 'Nome attività' non trovata nel foglio centrale degli aggiornamenti.");
      return 0;
    }

    // 3. Conta le righe che corrispondono all'attività
    var count = 0;
    var nomeAttivitaNorm = normalizzaStringa(nomeAttivita);
    
    for (var r = 1; r < data.length; r++) {
      var valoreCella = String(data[r][nomeAttivitaIdx]);
      if (normalizzaStringa(valoreCella) === nomeAttivitaNorm) {
        count++;
      }
    }

    return count;

  } catch (err) {
    Logger.log("Errore nel conteggio centralizzato degli aggiornamenti per '" + nomeAttivita + "': " + err.message);
    return 0;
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

/**
 * Funzione orchestratrice principale che gestisce la sequenza rigorosa:
 * 1. Creazione o verifica della riga nel foglio Parametri
 * 2. Sincronizzazione dati anagrafici (Data) e Digest dal Master
 * 3. Generazione Modulo di Iscrizione
 * 4. Generazione URL Modulo di Aggiornamento
 * 5. Generazione Locandina (PDF)
 * @param {string} nomeAttivita - Il nome esatto dell'attività.
 */
function sincronizzaAttivita(masterRowIndex) {
  if (!masterRowIndex || masterRowIndex < 2) return; // Salta l'intestazione o righe non valide

  // 1. Apertura del foglio Master
  var masterSpreadsheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  var dataSheet = masterSpreadsheet.getSheetByName(CONFIG.MASTER_SHEET_NAME);

  // 2. Individuazione dinamica della colonna del nome attività tramite getColumnIndex
  var colNomeIdx = getColumnIndex(dataSheet, CONFIG.COL_NOME_ATTIVITA);
  
  // 3. Estrazione del nome attività e dei valori dell'intera riga Master
  var nomeAttivita = dataSheet.getRange(masterRowIndex, colNomeIdx).getValue();
  if (!nomeAttivita || String(nomeAttivita).trim() === "") {
    Logger.log("Attivita vuota o non trovata alla riga Master: " + masterRowIndex);
    return;
  }
  nomeAttivitaNormalizzato = normalizzaStringa(nomeAttivita);

  var lastCol = dataSheet.getLastColumn();
  // var rowValues = dataSheet.getRange(masterRowIndex, 1, 1, lastCol).getValues()[0];

  // Step 1: Assicura l'esistenza della riga nel foglio Parametri
  var localRowIndex = getOrCreatelocalRow(nomeAttivita, true);
  if (!localRowIndex) {
    Logger.log("ERRORE CRITICO: Impossibile creare o trovare la riga per l'attività: " + nomeAttivita);
    return;
  }

  // Step 2: Verifica dello stato del Digest 
  // (restituisce true se allineati/uguali, false se modificati/diversi)
  var isAllineato = verificaDigestAttivita(nomeAttivita);
  if (isAllineato) {
    Logger.log("Step 2: Digest allineato. Nessuna modifica nel Master o nuovo aggiornamento.");
  } else {
    Logger.log("Step 2: Digest disallineato. Rilevate modifiche nel Master o nuovi aggiornamenti!");
  }

  // Step 3: Generazione del Modulo di Iscrizione (se non esiste già)
  var urlIscrizione = generaModuloIscrizionePerAttivita(localRowIndex, nomeAttivita);
  if (urlIscrizione) {
    Logger.log("Step 3: Modulo di iscrizione generato con successo.");
  } else {
    Logger.log("Step 3: Modulo di iscrizione già esistente o saltato.");
  }

  // Step 4: Generazione URL Modulo di Aggiornamento (se non esiste già)
  var urlAggiornamento = generaURLModuloAggiornamentoPerAttivita(localRowIndex);
  if (urlAggiornamento) {
    Logger.log("Step 4: URL di aggiornamento generato e salvato nei Parametri.");
  } else {
    Logger.log("Step 4: URL di aggiornamento già esistente o saltato.");
  }

  // Step 5: Generazione della Locandina (Eseguita per ultima e condizionata al digest)
  if (!isAllineato) {
    Logger.log("Step 5: Il digest è cambiato, procedo ad aggornare i permessi al modulo di iscrizione e a generare una nuova locandina...");

    // Step 5: Aggiorna i permessi di editing del form iscrizone (gestisce i cambi di proponente nel Master)
    aggiornaPermessiFormIscrizione(nomeAttivita);

    // Step 6: Ricrea la locandina
    var urlLocandina = generaLocandinaPerAttivita(nomeAttivita);
    if (urlLocandina) {
      Logger.log("Step 5: Locandina generata e Parametri aggiornati con successo.");
    } else {
      Logger.log("Step 5: Errore durante la generazione della locandina.");
    }
  } else {
    Logger.log("Step 5: Il digest non è cambiato, generazione locandina saltata.");
  }

    // STEP 7: Sincronizzazione con Google Calendar ---
    Logger.log("Step 6: Sincronizzazione evento nel Calendario di Google...");
    try {
      var eventId = sincronizzaEventoCalendario(localRowIndex);
      if (eventId) {
        Logger.log("Step 6: Evento calendar sincronizzato con successo (ID: " + eventId + ").");
      } else {
        Logger.log("Step 6: Sincronizzazione calendario saltata o non riuscita.");
      }
    } catch (calErr) {
      Logger.log("❌ Errore critico durante la sincronizzazione del calendario: " + calErr.message);
    }

  Logger.log("=== FINE SINCRONIZZAZIONE: " + nomeAttivita + " ===");
}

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
 * 2. COMPILAZIONE TEMPLATE E SALVATAGGIO PDF SU DRIVE
 * ==========================================
 */
function compilaESalvaPdfLocandina(rowMaster, rowParametri, nomeFilePdf) {
  var templateFile = DriveApp.getFileById(CONFIG.TEMPLATE_HTML_ID);
  var htmlContent = templateFile.getBlob().getDataAsString();
  
  // Applica le sostituzioni e pulisce i tag hidden
  var htmlCompilato = applicaDizionarioAutomatico(htmlContent, rowMaster, rowParametri);
  
  var blobHtml = Utilities.newBlob(htmlCompilato, 'text/html', 'temp_locandina.html');
  var pdfBlob = blobHtml.getAs('application/pdf').setName(nomeFilePdf);
  
  var targetFolder = DriveApp.getFolderById(CONFIG.FOLDER_PDF_ID);
  var existingFiles = targetFolder.getFilesByName(pdfBlob.getName());
  while (existingFiles.hasNext()) {
    existingFiles.next().setTrashed(true);
  }
  
  var pdfFile = targetFolder.createFile(pdfBlob);
  return pdfFile.getUrl();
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
 * ==========================================
 * 3. RICALCOLO DIGEST DAL MASTER E SCRITTURA SU PARAMETRI
 * ==========================================
 */ 
function ricalcolaEScriviDigestMasterParametri(sheetParametri, targetRowIndex, nomeAttivita) {
  var headersParametri = sheetParametri.getRange(1, 1, 1, sheetParametri.getLastColumn()).getValues()[0];
  var colIndexDigestParametri = -1;
  
  for (var c = 0; c < headersParametri.length; c++) {
    if (normalizzaStringa(headersParametri[c]) === "digest") {
      colIndexDigestParametri = c + 1;
      break;
    }
  }
  
  if (colIndexDigestParametri === -1) return; // Colonna Digest assente, usciamo silenziosamente
  
  // Apriamo il Master e troviamo la riga dell'attività
  var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
  var sheetMaster = ssMaster.getSheetByName(CONFIG.MASTER_SHEET_NAME);
  var masterTargetRowIndex = trovaIndiceRigaAttivita(sheetMaster, nomeAttivita);
  
  if (masterTargetRowIndex !== -1) {
    var rowValuesMaster = sheetMaster.getRange(masterTargetRowIndex, 1, 1, sheetMaster.getLastColumn()).getValues()[0];
    var numAggiornamenti = contaAggiornamentiAttivita(nomeAttivita);
    var nuovoDigest = calcolaHashRiga(rowValuesMaster,numAggiornamenti);
    
    sheetParametri.getRange(targetRowIndex, colIndexDigestParametri).setValue(nuovoDigest);
  }
}

/** 
 * ==========================================
 * 4. FINALIZZAZIONE PARAMETRI (Orchestratore della scrittura)
 * ==========================================
 */
function finalizzaAggiornamentoParametri(nomeAttivita, pdfUrl) {
  var ssParametri = SpreadsheetApp.getActiveSpreadsheet();
  var sheetParametri = ssParametri.getSheetByName(CONFIG.SHEET_PARAMETRI);
  
  var targetRowIndex = trovaIndiceRigaAttivita(sheetParametri, nomeAttivita);
  if (targetRowIndex === -1) {
    throw new Error("Attività '" + nomeAttivita + "' non trovata nel foglio Parametri.");
  }
  
  // A. Scrive l'URL della locandina
  scriviUrlLocandina(sheetParametri, targetRowIndex, pdfUrl);
  
  // B. Ricalcola il digest dal Master e lo aggiorna su Parametri
  ricalcolaEScriviDigestMasterParametri(sheetParametri, targetRowIndex, nomeAttivita);
}

/**
 * ===================================================
 */


function generaLocandinaPerAttivita(nomeAttivita) {
  if (!nomeAttivita || typeof nomeAttivita !== 'string') {
    Logger.log("ERRORE: Nome attività non valido.");
    return null;
  }
  nomeAttivita = nomeAttivita.trim();
  Logger.log("=== AVVIO GENERAZIONE LOCANDINA: " + nomeAttivita + " ===");

  try {
    // 1. Recupero esplicito dei dizionari dai fogli
    var ssParametri = SpreadsheetApp.getActiveSpreadsheet();
    var sheetParametri = ssParametri.getSheetByName(CONFIG.SHEET_PARAMETRI);
    var rowParametri = getRowAsDictionary(sheetParametri, nomeAttivita);
    if (!rowParametri) throw new Error("Attività non trovata nel foglio Parametri: " + nomeAttivita);
    
    var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
    var sheetMaster = ssMaster.getSheetByName(CONFIG.MASTER_SHEET_NAME);
    var rowMaster = getRowAsDictionary(sheetMaster, nomeAttivita);
    if (!rowMaster) throw new Error("Attività non trovata nel foglio Master: " + nomeAttivita);

    // 2. Creazione al volo del nome file pulito
    var prefissoData = ottieniPrefissoData(rowMaster["data"]);
    var nomeFilePdf = prefissoData + "_" + nomeAttivita + " - Locandina.pdf";

    // 3. Iniezione sezione aggiornamenti nel master
    rowMaster["sezione_aggiornamenti"] = compilaSezioneAggiornamenti(nomeAttivita);

    // 4. Generazione e salvataggio PDF su Drive
    var pdfUrl = compilaESalvaPdfLocandina(rowMaster, rowParametri, nomeFilePdf);

    // 5. Finalizzazione aggiornamenti su Parametri (URL + Digest)
    finalizzaAggiornamentoParametri(nomeAttivita, pdfUrl);

    Logger.log("=== COMPLETATO CON SUCCESSO: " + pdfUrl + " ===");
    return pdfUrl;

  } catch (err) {
    Logger.log("ERRORE in generaLocandinaPerAttivita: " + err.message);
    return null;
  }
}

/**
 * Aggiorna i permessi di editor sia sul Google Form di iscrizione che sul Google Sheet
 * delle risposte associato, rimuovendo i permessi ai vecchi proponenti e assegnandoli
 * esclusivamente al proponente letto rigorosamente dalla colonna "proposto_da" del Master.
 */
function aggiornaPermessiFormIscrizione(nomeAttivita) {
  if (!nomeAttivita || typeof nomeAttivita !== 'string') return;
  nomeAttivita = nomeAttivita.trim();

  try {
    // 1. Legge il Master per trovare il proponente
    var masterSpreadsheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
    var dataSheet = masterSpreadsheet.getSheetByName(CONFIG.MASTER_SHEET_NAME) || masterSpreadsheet.getSheets()[0];
    var d = getRowAsDictionary(dataSheet, nomeAttivita);
    if (!d) {
      Logger.log("Attività non trovata nel foglio Master: " + nomeAttivita);
      return;
    }

    var emailProponenteCorrente = "";
    for (var key in d) {
      if (normalizzaStringa(key) === "proposto_da") {
        emailProponenteCorrente = String(d[key]).trim().toLowerCase();
        break;
      }
    }

    if (!emailProponenteCorrente || emailProponenteCorrente.indexOf('@') === -1) {
      throw new Error("Colonna 'proposto_da' mancante, vuota o con email non valida nel foglio Master per l'attività: " + nomeAttivita);
    }

    // 2. Legge il foglio Parametri per recuperare l'URL del modulo di iscrizione
    var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
    if (!scriptSheet) return;

    var localRowIndex = trovaIndiceRigaAttivita(scriptSheet, nomeAttivita);
    if (!localRowIndex || localRowIndex === -1) return;

    var iscrizioneColIndex = getColumnIndex(scriptSheet, CONFIG.COL_ISCRIZIONE);
    var formUrl = scriptSheet.getRange(localRowIndex, iscrizioneColIndex).getValue();
    if (!formUrl || typeof formUrl !== 'string' || formUrl.trim() === "") return;

    // 3. Estrae l'ID del Form dall'URL
    var match = formUrl.match(/\/d\/([a-zA-Z0-9-_]+)/);
    if (!match || !match[1]) {
      Logger.log("Impossibile estrarre l'ID del form dall'URL: " + formUrl);
      return;
    }
    var formId = match[1];

    var utenteEsecutore = Session.getActiveUser().getEmail().toLowerCase();

    // ==========================================
    // 4. GESTIONE PERMESSI GOOGLE FORM
    // ==========================================
    var formFile = DriveApp.getFileById(formId);
    var proprietarioForm = formFile.getOwner().getEmail().toLowerCase();

    var editorFormAttuali = formFile.getEditors();
    for (var i = 0; i < editorFormAttuali.length; i++) {
      var emailEditor = editorFormAttuali[i].getEmail().toLowerCase();
      if (emailEditor !== proprietarioForm && emailEditor !== utenteEsecutore && emailEditor !== emailProponenteCorrente) {
        try {
          formFile.removeEditor(emailEditor);
          Logger.log("Form - Rimosso permesso di editor precedente a: " + emailEditor);
        } catch (errRem) {
          Logger.log("Form - Impossibile rimuovere i permessi a " + emailEditor + ": " + errRem.message);
        }
      }
    }

    if (emailProponenteCorrente !== proprietarioForm && emailProponenteCorrente !== utenteEsecutore) {
      formFile.addEditor(emailProponenteCorrente);
      Logger.log("Form - Permessi di Editor assegnati al proponente: " + emailProponenteCorrente);
    }

    // ==========================================
    // 5. GESTIONE PERMESSI GOOGLE SHEET RISPOSTE
    // ==========================================
    var form = FormApp.openById(formId);
    var responseSheetId = form.getDestinationId();

    if (responseSheetId) {
      var sheetFile = DriveApp.getFileById(responseSheetId);
      var proprietarioSheet = sheetFile.getOwner().getEmail().toLowerCase();

      var editorSheetAttuali = sheetFile.getEditors();
      for (var j = 0; j < editorSheetAttuali.length; j++) {
        var emailEditorSheet = editorSheetAttuali[j].getEmail().toLowerCase();
        if (emailEditorSheet !== proprietarioSheet && emailEditorSheet !== utenteEsecutore && emailEditorSheet !== emailProponenteCorrente) {
          try {
            sheetFile.removeEditor(emailEditorSheet);
            Logger.log("Sheet Risposte - Rimosso permesso di editor precedente a: " + emailEditorSheet);
          } catch (errRemSheet) {
            Logger.log("Sheet Risposte - Impossibile rimuovere i permessi a " + emailEditorSheet + ": " + errRemSheet.message);
          }
        }
      }

      if (emailProponenteCorrente !== proprietarioSheet && emailProponenteCorrente !== utenteEsecutore) {
        sheetFile.addEditor(emailProponenteCorrente);
        Logger.log("Sheet Risposte - Permessi di Editor assegnati al proponente: " + emailProponenteCorrente);
      }
    } else {
      Logger.log("Nessun Google Sheet di destinazione collegato trovato per il form: " + formId);
    }

  } catch (err) {
    Logger.log("ERRORE durante la gestione dei permessi (Form e Sheet) per '" + nomeAttivita + "': " + err.message);
  }
}

/**
 * Genera il modulo di iscrizione duplicando il template e collegandolo al foglio risposte.
 * @param {string} nomeAttivita - Il nome esatto dell'attività.
 * @return {string|null} L'URL del modulo o null.
 */
function generaModuloIscrizionePerAttivita(localRowIndex, nomeAttivita) {
  if (!localRowIndex) return null;

  // 1. Ottiene direttamente il foglio Parametri attivo
  var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!scriptSheet) return null;

  // 2. Ricava il nome dell'attività leggendo la cella della riga nota
  var colNomeIdx = getColumnIndex(scriptSheet, CONFIG.COL_ATTIVITA || "Nome attività");
  if (!colNomeIdx || colNomeIdx === -1) return null;
  
  var nomeAttivita = scriptSheet.getRange(localRowIndex, colNomeIdx).getValue();
  if (!nomeAttivita || typeof nomeAttivita !== 'string') return null;
  nomeAttivita = nomeAttivita.trim();

  // 1. Individuazione delle cartelle di lavoro su Google Drive basate sulle CONFIG
  var rootFolders = DriveApp.getFoldersByName(CONFIG.ROOT_FOLDER);
  if (!rootFolders.hasNext()) return null;
  var rootFolder = rootFolders.next();
  var templateFolder = rootFolder.getFoldersByName(CONFIG.SUB_TEMPLATE).next();
  
  var moduliFolders = rootFolder.getFoldersByName(CONFIG.SUB_MODULI);
  var moduliFolder = moduliFolders.hasNext() ? moduliFolders.next() : rootFolder.createFolder(CONFIG.SUB_MODULI);
  
  // 2. Sfruttiamo il servizio di utilità per aprire il Master e ottenere la riga come dizionario
  var masterSpreadsheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  var dataSheet = masterSpreadsheet.getSheetByName(CONFIG.MASTER_SHEET_NAME) || masterSpreadsheet.getSheets()[0];
  
  // Funzione di servizio esistente che mappa intestazioni e valori della riga
  var d = getRowAsDictionary(dataSheet, nomeAttivita);
  if (!d) {
    Logger.log("Attività non trovata nel foglio Master: " + nomeAttivita);
    return null;
  }

  var infoIscrizione = d["Info iscrizione"] ? String(d["Info iscrizione"]).trim() : "";

  // 3. Ricerca normalizzata dell'email del proponente nel dizionario (colonna "Proposto da")
  var emailProponente = "";
  for (var key in d) {
    var keyNorm = normalizzaStringa(key);
    if (keyNorm === "proposto_da" || keyNorm === "proponente") {
      emailProponente = String(d[key]).trim();
      break;
    }
  }

  // 4. Apertura del foglio Parametri locale e controllo esistenza riga/URL
  var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!scriptSheet) return null;

  var iscrizioneColIndex = getColumnIndex(scriptSheet, CONFIG.COL_ISCRIZIONE);
  var existingUrl = scriptSheet.getRange(localRowIndex, iscrizioneColIndex).getValue();
  if (existingUrl && String(existingUrl).trim() !== "") return null; // Salta se l'URL esiste già

  // 5. Duplicazione del template del Modulo di Iscrizione nella cartella moduli
  var templateFiles = templateFolder.getFilesByName(CONFIG.TEMPLATE_MODULO_ISCRIZIONE);
  if (!templateFiles.hasNext()) return null;
  
  var duplicatedFormFile = templateFiles.next().makeCopy("Iscrizione - " + nomeAttivita, moduliFolder);
  
  // 6. Configurazione del Form (Titolo e testo di aiuto)
  var form = FormApp.openById(duplicatedFormFile.getId());
  form.setTitle("Modulo di iscrizione: " + nomeAttivita);

  var items = form.getItems();
  for (var k = 0; k < items.length; k++) {
    if (items[k].getTitle().trim().toLowerCase() === "note") {
      if (infoIscrizione !== "") items[k].setHelpText(infoIscrizione);
      break;
    }
  }
  
  // 7. Creazione e associazione del Google Sheet per la raccolta delle risposte
  var responseSpreadsheet = SpreadsheetApp.create(nomeAttivita);
  DriveApp.getFileById(responseSpreadsheet.getId()).moveTo(moduliFolder);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, responseSpreadsheet.getId());
  responseSpreadsheet.getSheets()[0].setName("Iscrizioni");
  
  // 9. Scrittura dell'URL pubblico nel foglio Parametri e chiusura
  var formUrl = "https://docs.google.com/forms/d/" + form.getId() + "/viewform";
  scriptSheet.getRange(localRowIndex, iscrizioneColIndex).setValue(formUrl);
  
  Logger.log("Modulo di iscrizione generato per: " + nomeAttivita);
  return formUrl;
}

/**
 * Genera l'URL precompilato per il modulo di aggiornamento dell'attività,
 * partendo direttamente dall'indice di riga nel foglio locale Parametri.
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @return {string|null} L'URL generato o null.
 */
function generaURLModuloAggiornamentoPerAttivita(localRowIndex) {
  if (!localRowIndex || localRowIndex < 2) return null;

  // 1. Ottiene il foglio Parametri attivo
  var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!scriptSheet) return null;
  
  // 2. Ricava il nome dell'attività leggendo la cella della riga nota nel foglio Parametri
  var colNomeIdx = getColumnIndex(scriptSheet, CONFIG.COL_NOME_ATTIVITA);
  var nomeAttivita = scriptSheet.getRange(localRowIndex, colNomeIdx).getValue();
  if (!nomeAttivita || typeof nomeAttivita !== 'string') return null;
  nomeAttivita = nomeAttivita.trim();

  // 3. Controlla se l'URL di aggiornamento esiste già
  var aggiornamentiColIndex = getColumnIndex(scriptSheet, CONFIG.COL_AGGIORNAMENTI);
  var existingUrl = scriptSheet.getRange(localRowIndex, aggiornamentiColIndex).getValue();
  if (existingUrl && String(existingUrl).trim() !== "") return null;

  // 4. Genera e salva l'URL precompilato nel foglio Parametri
  var urlPrecompilato = CONFIG.BASE_FORM_AGGIORNAMENTI_URL + "?" + CONFIG.ENTRY_ID_AGGIORNAMENTO + "=" + encodeURIComponent(nomeAttivita);
  scriptSheet.getRange(localRowIndex, aggiornamentiColIndex).setValue(urlPrecompilato);
  
  Logger.log("URL di aggiornamento generato per: " + nomeAttivita);
  return urlPrecompilato;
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
    // Apre il file delle risposte tramite ID definito in CONFIG
    if (!CONFIG.MASTER_RISPOSTE_AGG_ID || CONFIG.MASTER_RISPOSTE_AGG_ID.indexOf("INSERISCI") !== -1) {
      Logger.log("ERRORE: MASTER_RISPOSTE_AGG_ID non è stato configurato correttamente in CONFIG.");
      return aggiornamenti;
    }
    
    var spreadsheet = SpreadsheetApp.openById(CONFIG.MASTER_RISPOSTE_AGG_ID);
    var sheet = spreadsheet.getSheetByName("Risposte");
    
    if (!sheet) {
      Logger.log("ERRORE: La scheda 'Risposte' non è stata trovata nel file delle risposte.");
      return aggiornamenti;
    }
    
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) {
      Logger.log("Il foglio delle risposte è vuoto o contiene solo l'intestazione.");
      return aggiornamenti;
    }
    
    var headers = data[0];
    var idxTimestamp = headers.indexOf("Informazioni cronologiche");
    var idxNome = headers.indexOf("Nome attività");
    var idxAggiornamento = headers.indexOf("Aggiornamento");
    
    if (idxNome === -1 || idxAggiornamento === -1) {
      Logger.log("ERRORE: Colonne 'Nome attività' o 'Aggiornamento' non trovate nel foglio risposte.");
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
    
    Logger.log("Trovati " + aggiornamenti.length + " aggiornamenti per l'attività: " + nomeAttivita);
    
  } catch (err) {
    Logger.log("Errore durante la lettura degli aggiornamenti: " + err.toString());
  }
  
  return aggiornamenti;
}

/**
 * Crea o aggiorna un evento nel Calendario di Google per una specifica attività,
 * basandosi sulla riga del foglio Parametri e sui dati aggiornati del Master.
 * 
 * @param {number} localRowIndex - L'indice della riga nel foglio Parametri.
 * @return {string|null} L'ID dell'evento in calendario o null in caso di errore.
 */
function sincronizzaEventoCalendario(localRowIndex) {
  if (!localRowIndex || localRowIndex < 2) return null;

  // 1. Ricava il nome dell'attività dalla riga Parametri usando il nostro getter
  var nomeAttivita = getParameterByName(localRowIndex, CONFIG.COL_NOME_ATTIVITA || CONFIG.COL_ATTIVITA || "Nome attività");
  if (!nomeAttivita) return null;
  nomeAttivita = String(nomeAttivita).trim();

  // 2. Recupera i dati completi dal Master (in sola lettura)
  var masterSpreadsheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  var dataSheet = masterSpreadsheet.getSheetByName(CONFIG.MASTER_SHEET_NAME) || masterSpreadsheet.getSheets()[0];
  var d = getRowAsDictionary(dataSheet, nomeAttivita);
  if (!d) return null;

  // Estrai i campi chiave
  // Estrai i campi chiave usando le chiavi normalizzate del dizionario
  var titoloEvento = "Escursione: " + nomeAttivita;
  
  // Chiavi normalizzate basate sui nomi reali del Master
  var descrizioneMaster = d[normalizzaStringa("Descrizione in breve")] || "Nessuna descrizione disponibile.";
  var luogo = d[normalizzaStringa("Catena / Luogo")] || ""; // con fallback sicuro se serve
  var data = d[normalizzaStringa("Data")];

  // Controllo rigoroso: la data DEVE esistere nel Master, nessun fallback silenzioso a oggi
  if (!data) {
    throw new Error("Data mancante nel Master per l'attività '" + nomeAttivita + "'. Impossibile sincronizzare il calendario.");
  }

  if (! (data instanceof Date)) {
    throw new Error("Formato data non valido nel Master per l'attività '" + nomeAttivita);
  }

  // 3. Recupera i link utili dal foglio Parametri tramite getParameterByName
  var urlIscrizione = getParameterByName(localRowIndex, CONFIG.COL_ISCRIZIONE) || "";
  var urlLocandina = getParameterByName(localRowIndex, CONFIG.COL_LOCANDINA || "Locandina") || "";

  // 4. Costruisci la descrizione ricca per l'utente
  var descrizioneEvento = descrizioneMaster + "\n\n" +
    "----------------------------------------\n" +
    (urlLocandina ? "📄 Visualizza Locandina: " + urlLocandina + "\n" : "") +
    (urlIscrizione ? "📝 Modulo di Iscrizione: " + urlIscrizione + "\n" : "") +
    "----------------------------------------";

  // 5. Gestione dell'ID Evento nel foglio Parametri
  var colCalendarioName = CONFIG.COL_CALENDAR_ID || CONFIG.COL_CALENDARIO || "Calendario";
  var eventId = getParameterByName(localRowIndex, colCalendarioName);
  
  // Apri il calendario configurato
     var calendar = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID);
  // var calendar=CalendarApp.getDefaultCalendar()
  if (!calendar) {
    Logger.log("Calendario non trovato o non accessibile: " + calendarId);
    return null;
  }

  var targetEvent = null;
  if (eventId && String(eventId).trim() !== "") {
    try {
      targetEvent = calendar.getEventById(String(eventId).trim());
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
    var dataFine = new Date(data.getTime() + DUE_ORE_MS);
    
    var nuovoEvento = calendar.createEvent(titoloEvento, data, dataFine, {
      description: descrizioneEvento,
      location: luogo
    });

    // Salva il nuovo ID nel foglio Parametri sfruttando il setter centralizzato
    setParameterByName(localRowIndex, colCalendarioName, nuovoEvento.getId());
    
    Logger.log("Nuovo evento calendario creato per: " + nomeAttivita);
    eventoFinal = nuovoEvento;
  }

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

  return null;
}

// ==========================================
// FUNZIONI DI TEST
// ==========================================

 var attivitaDaTestare = "Malga Primaluna di Sopra";
 // var indiceDaTestare = 19;
 var indiceDaTestare = 21;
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
  var esito = generaLocandinaPerAttivita(attivitaDaTestare);
  Logger.log("Test Locandina - Esito: " + esito);
}

function testGeneraModuloPerNome() {
  var nomeAttivitaDaTestare = "Malga Primaluna di Sopra";
  var url = generaModuloIscrizionePerAttivita(nomeAttivitaDaTestare);
  Logger.log("Test Modulo - URL: " + url);
}

function testGeneraURLAggiornamentoMalga() {
  var nomeAttivitaDaTestare = "Malga Primaluna di Sopra";
  var url = generaURLModuloAggiornamentoPerAttivita(nomeAttivitaDaTestare);
  Logger.log("Test URL Aggiornamento - URL: " + url);
}

function testGetAggiornamenti() {
  // Sostituisci con il nome esatto di un'attività che ha ricevuto almeno una risposta nel form
  var attivitaDaTestare = "Malga Primaluna di Sopra"; 
  
  Logger.log("=== INIZIO TEST RECUPERO AGGIORNAMENTI ===");
  var risulati = getAggiornamentiPerAttivita(attivitaDaTestare);
  
  if (risulati.length > 0) {
    for (var i = 0; i < risulati.length; i++) {
      Logger.log("[" + (i + 1) + "] Data: " + risulati[i].data + " | Testo: " + risulati[i].testo);
    }
  } else {
    Logger.log("Nessun aggiornamento trovato per questa attività (verifica che il nome corrisponda esattamente a quello registrato nel form).");
  }
  Logger.log("=== FINE TEST ===");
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
  aggiornaPermessiFormIscrizione(attivitaDaTestare);
  
  Logger.log("==========================================");
  Logger.log("TEST PERMESSI COMPLETATO");
  Logger.log("==========================================");
}

/**
 * Funzione di test per verificare il corretto conteggio degli aggiornamenti 
 * nel Google Sheet centralizzato per l'attività definita in 'attivitaDaTestare'.
 */
function testContaAggiornamentiAttivita() {
  // Verifica che la variabile globale sia definita
  if (typeof attivitaDaTestare === 'undefined' || !attivitaDaTestare) {
    Logger.log("ERRORE: La variabile globale 'attivitaDaTestare' non è definita o è vuota.");
    return;
  }
  
  Logger.log("==========================================");
  Logger.log("INIZIO TEST CONTO AGGIORNAMENTI PER: " + attivitaDaTestare);
  Logger.log("==========================================");

  // Apertura del foglio Parametri locale
  var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
  if (!scriptSheet) {
    Logger.log("ERRORE: Foglio parametri '" + CONFIG.SHEET_PARAMETRI + "' non trovato.");
    return;
  }

  // Individuazione della riga dell'attività
  var localRowIndex = trovaIndiceRigaAttivita(scriptSheet, attivitaDaTestare);
  if (!localRowIndex || localRowIndex === -1) {
    Logger.log("ERRORE: Riga non trovata nel foglio Parametri per l'attività: " + attivitaDaTestare);
    return;
  }

  // Esecuzione del conteggio
  var numeroAggiornamenti = contaAggiornamentiAttivita(scriptSheet, localRowIndex, attivitaDaTestare);
  
  Logger.log("Risultato: Trovati " + numeroAggiornamenti + " aggiornamenti per l'attività '" + attivitaDaTestare + "'.");
  Logger.log("==========================================");
  Logger.log("TEST CONTO AGGIORNAMENTI COMPLETATO");
  Logger.log("==========================================");
}

/**
 * Funzione di test focalizzata esclusivamente sulla sincronizzazione del calendario,
 * partendo direttamente da una riga nota del foglio locale Parametri.
 */
function testSincronizzaCalendario() {
  // Scegli l'indice della riga nel foglio Parametri da testare (es. riga 2, 3, ecc.)
  var localRowIndexTest = 7; 

  Logger.log("=== INIZIO TEST CALENDARIO ===");
  Logger.log("Test in corso sulla riga Parametri n. " + localRowIndexTest);

  try {
    // 1. Verifica preliminare che il foglio Parametri esista e contenga dati a quella riga
    var scriptSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var scriptSheet = scriptSpreadsheet.getSheetByName(CONFIG.SHEET_PARAMETRI);
    if (!scriptSheet) {
      Logger.log("❌ Test fallito: Il foglio Parametri '" + CONFIG.SHEET_PARAMETRI + "' non esiste.");
      return;
    }

    var lastRow = scriptSheet.getLastRow();
    if (localRowIndexTest > lastRow) {
      Logger.log("❌ Test fallito: La riga " + localRowIndexTest + " non esiste nel foglio Parametri (ultima riga: " + lastRow + ").");
      return;
    }

    // Mostra il nome dell'attività associato a quella riga per controllo
    var nomeAttivita = getParameterByName(localRowIndexTest, CONFIG.COL_NOME_ATTIVITA || CONFIG.COL_ATTIVITA || "Nome attività");
    Logger.log("📋 Attività trovata alla riga " + localRowIndexTest + ": '" + (nomeAttivita || "Senza nome") + "'");

    if (!nomeAttivita) {
      Logger.log("⚠️ Attenzione: La riga selezionata non ha un nome attività valido. Il test potrebbe fallire.");
    }

    // 2. Esecuzione della funzione di sincronizzazione calendario
    Logger.log("Avvio sincronizzazione evento calendario...");
    var eventId = sincronizzaEventoCalendario(localRowIndexTest);

    if (eventId) {
      Logger.log("✅ Test completato con successo!");
      Logger.log("🆔 ID dell'evento Google Calendar associato/aggiornato: " + eventId);
    } else {
      Logger.log("⚠️ La funzione ha restituito null. Controlla i log precedenti per eventuali errori (es. dati Master mancanti o calendario non accessibile).");
    }

  } catch (e) {
    Logger.log("❌ Errore critico durante il test del calendario: " + e.message);
    Logger.log("Stack trace: " + e.stack);
  }

  Logger.log("=== FINE TEST CALENDARIO ===");
}
