/**
 * Legge una riga specifica di un foglio e restituisce un dizionario (oggetto)
 * che associa l'intestazione della colonna (normalizzata) al valore della cella.
 * 
 * @param {Sheet} sheet - L'oggetto Google Sheet da cui leggere.
 * @param {number} rowIndex - L'indice della riga da estrarre (1-based).
 * @return {Object} Un dizionario chiave-valore { [intestazioneNormalizzata]: valore }.
 */
// Cerca la riga delle intestazioni e la colonna del nome dell'attività in un foglio (master o parametri)
function localizzaNomeAttivita(dati) {
  var riga = -1;
  var colonna = -1;
  var targetHeader = -1;
  // 1. Cerchiamo la riga e la colonna scorrendo le righe
  for (var r = 0; r < dati.length; r++) {
    var c = dati[r].findIndex(cell => normalizzaStringa(cell) === normalizzaStringa(CONFIG.COL_NOME_ATTIVITA));
    if (c !== -1) {
      riga = r;
      colonna = c;
      break; // Trovato! Usciamo dal ciclo delle righe
    }
  }
  if (riga === -1) {
    Logger.log("❌ Non trovo la riga delle intestazioni nel foglio master");
    return null;
  }
  return {
    "riga": riga,
    "colonna": colonna 
  }
}

/**
 * Legge una riga specifica di un foglio e restituisce un dizionario (oggetto)
 * che associa l'intestazione della colonna (normalizzata) al valore della cella.
 * 
 * @param {Sheet} sheet - L'oggetto Google Sheet da cui leggere.
 * @param {number} rowIndex - L'indice della riga da estrarre (1-based).
 * @return {Object} Un dizionario chiave-valore { [intestazioneNormalizzata]: valore }.
 */
const getRowAsDictionaryFast = (dati, coordAttivita, k) => {
  // 1. Se la cella chiave nella colonna 'c' della riga 'k' è vuota, restituisce null
  if (!dati[k] || !dati[k][coordAttivita.colonna] || String(dati[k][coordAttivita.colonna]).trim() === "") {
    return null;
  }
  const headers = dati[coordAttivita.riga];
  const rowValues = dati[k];
  const rowDict = headers.reduce((acc, header, index) => {
    acc[normalizzaStringa(header)] = rowValues[index] !== undefined ? rowValues[index] : "";
    return acc;
  }, {});
  return rowDict;
};

/**
 * Sincronizza in batch le attività dal foglio Master:
 * - Trova dinamicamente l'intestazione ("Nome attività") saltando righe vuote o titoli iniziali.
 * - Legge tutto il blocco in memoria per efficienza.
 * - Gestisce un budget dinamico di operazioni "pesanti" (nuove attività o digest cambiato) e "leggere" (digest invariato).
 * - Passa l'indice corretto della riga alla funzione sincronizzaAttivita.
 * 
 * @param {number} maxAggiornamentiPesanti - Il tetto massimo di elaborazioni pesanti (default: 20).
 * @param {number} tempoLimiteSecondi - Timeout di sicurezza in secondi (default: 240).
 */
function sincronizzaBatchMaster() {
/**
  maxAggiornamentiPesanti = maxAggiornamentiPesanti || 20;
  tempoLimiteSecondi = tempoLimiteSecondi || 240;
  
  var startTime = new Date().getTime();
  
  // Assicurati che MASTER_SPREADSHEET_ID sia definito correttamente nel tuo CONFIG o nelle variabili globali
  var ssMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID);
  var sheetMaster = ssMaster.getSheetByName("Master") || ssMaster.getSheets()[0];
  
  // 1. Carica tutto il foglio in memoria in un sol colpo
  var datiMaster = sheetMaster.getDataRange().getValues();
  if (datiMaster.length < 2) {
    Logger.log("ℹ️ Il foglio Master è vuoto.");
    return;
  }

  // 2. Trova dinamicamente la riga delle intestazioni usando normalizzaStringa
  var headerRowIndex = -1;
  var headers = [];
  var targetCercato = normalizzaStringa("Nome attività");

  for (var r = 0; r < datiMaster.length; r++) {
    var rigaCorrente = datiMaster[r];
    var idxCerca = rigaCorrente.map(function(cell) { 
      return normalizzaStringa(cell); 
    }).indexOf(targetCercato);
    
    if (idxCerca !== -1) {
      headerRowIndex = r;
      headers = rigaCorrente;
      break;
    }
  }

  if (headerRowIndex === -1) {
    Logger.log("Impossibile trovare la riga delle intestazioni (manca 'Nome attività') nel Master.");
    return;
  }

  var idxNomeAttivita = headers.map(function(cell) { 
    return normalizzaStringa(cell); 
  }).indexOf(targetCercato);

  var aggiornamentiPesantiEffettivati = 0;
  var elaborazioniLeggereEffettuate = 0;
*/
/**
 * Inizializzazione del timer
 */
  tempoLimiteSecondi = 240;
  var startTime = new Date().getTime();

  var n = 21;

  // 2. Fogli locali del file attivo

  Logger.log("Acquisisco come array il foglio locale e il foglio master")
  try {
    var sheetMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID).getSheetByName(CONFIG.MASTER_SHEET_NAME);
    var datiMaster = sheetMaster.getDataRange().getValues();
    var sheetParametri = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
    var datiParametri = sheetParametri.getDataRange().getValues();
  } catch {
    Logger.log("❌ Non riesco ad acquisire il foglio locale o il foglio master")
    return;
  }

  Logger.log("Acquisisco le coordinate della cella " + CONFIG.COL_NOME_ATTIVITA + " nell'intestazione dei due array");
  const coordAttivitaMaster = localizzaNomeAttivita(datiMaster);
  const coordAttivitaParametri = localizzaNomeAttivita(datiParametri);

  // 3. Cicla su righe successive
//  for (var i = coordAttivitaMaster.riga + 1; i < datiMaster.length; i++) {
  for (var i = n; i < datiMaster.length; i++) {
    Logger.log("  Elaboro la riga " + (i + 1) + " nel foglio Master");
    Logger.log("  Estraggo la riga del Master come dizionario")
    const masterRow = {
      "content": getRowAsDictionaryFast(datiMaster, coordAttivitaMaster, i),
      "index": i
    }
    const nomeAttivita = datiMaster[i][coordAttivitaMaster.colonna];
    Logger.log("  Estraggo il nome dell'attività: "+ nomeAttivita)
   if (!nomeAttivita) {
      continue; // Salta le righe vuote
    }

    Logger.log("  Calcolo la riga corrispondente nei parametri");
    let indiceRigaParametri = datiParametri.findIndex(row => row[coordAttivitaParametri.colonna] === nomeAttivita);
    // Se la riga non esiste la crea
    if ( indiceRigaParametri === -1) {
    Logger.log("  La riga non esiste, quindi la creo");
      const numCols = datiParametri[coordAttivitaParametri.riga].length;
      const nuovaRiga = Array.from({ length: numCols }, (_, index) => index === coordAttivitaParametri.colonna ? nomeAttivita : "");
      // Qui non è necessario sincronizzare il foglio "Parametri", la riga resta solo nell'array interno
      datiParametri.push(nuovaRiga);
      indiceRigaParametri = datiParametri.length -1;
    }
    const parameterRow = {
      "content": getRowAsDictionaryFast(datiParametri, coordAttivitaParametri, indiceRigaParametri),
      "index": indiceRigaParametri
    }

    /**
     * Esecuzione della sincronizzazione del contenuto relativo ad una attività sul master
     * con la riga corrispondente nel foglio dei parametri. Se la riga corrispondente non esiste
     * ancora viene creatia. Eventuali variazioni dei campi del master portano al ricalcolo
     * della locandina e altre sincronizzazioni.
     */
    sincronizzaAttivita(masterRow, parameterRow, sheetParametri);

    // Calcolo tempo di esecuzione ed interruzzione al timeout
    var elapsedTimeSeconds = (new Date().getTime() - startTime) / 1000;
    if (elapsedTimeSeconds > tempoLimiteSecondi) {
      Logger.log("⏱️ Tempo limite di sicurezza raggiunto (" + elapsedTimeSeconds.toFixed(1) + "s). Interruzione batch.");
      break;
    }
/**
    var riga = datiMaster[i];
    var nomeAttivita = riga[idxNomeAttivita] ? String(riga[idxNomeAttivita]).trim() : "";
    


    // Indice di riga reale nel foglio (1-based)
    var masterRowIndex = i + 1;

    // Verifichiamo se l'attività esiste già nel foglio "Parametri" locale
    var localRowIndex = getOrCreateLocalRow(nomeAttivita, false);
    var esisteLocalmente = (localRowIndex !== null && localRowIndex !== undefined && localRowIndex > 0);

    var digestUguale = false;
    if (esisteLocalmente) {
      try {
        digestUguale = verificaDigestAttivita(nomeAttivita);
      } catch (err) {
        Logger.log("⚠️ Impossibile verificare il digest per '" + nomeAttivita + "': " + err.message);
        digestUguale = false;
      }
    }

    try {

      var masterRow = {
        content: getRowAsDictionaryFast(datiMaster, masterRowIndex),
        index: masterRowIndex
      }
      var nomeAttivita= masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
      var parameterRow = getRowAsDictionaryByNameFast(datiParametri,nomeAttivita);

      var localCTX = {
        "masterRow": masterRow,
        "parameterRow": parmaeterRoad,
        "nomeAttivita": nomeAttivita
      }

      // Esegue sempre la sincronizzazione passando l'indice della riga
      sincronizzaAttivita(masterRowIndex);

      // Classificazione ai fini del budget
      if (esisteLocalmente && digestUguale) {
        // Esisteva già ed il digest è identico -> Elaborazione leggera (conta 0)
        elaborazioniLeggereEffettuate++;
      } else {
        // Nuova attività o digest cambiato -> Pesante (consuma 1 unità del budget)
        aggiornamentiPesantiEffettivati++;
        var motivo = !esisteLocalmente ? "nuova attività da creare" : "digest cambiato";
        Logger.log("🔄 Sincronizzazione pesante (" + motivo + ") per: " + nomeAttivita + " (Budget: " + aggiornamentiPesantiEffettivati + "/" + maxAggiornamentiPesanti + ")");
        
        if (aggiornamentiPesantiEffettivati >= maxAggiornamentiPesanti) {
          Logger.log("🛑 Raggiunto il budget massimo di sincronizzazioni pesanti.");
          break;
        }
      }
    } catch (err) {
      Logger.log("❌ Errore durante la sincronizzazione dell'attività '" + nomeAttivita + "': " + err.message);
    }
    */
  }
  // Logger.log("📊 Riepilogo Batch: Eseguite " + aggiornamentiPesantiEffettivati + " pesanti e " + elaborazioniLeggereEffettuate + " leggere.");
}