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
  // Inizializzazione del PropertiesService
  const props = PropertiesService.getScriptProperties();
  /**
   * Inizializzazione del timer
   */
  const tempoLimiteSecondi = 240;
  const startTime = new Date().getTime();
  var elapsedTimeSeconds = 0;
  /**
   * Genera i contesto con
   * - l'accesso al foglio master
   * - l'accesso al foglio parametri
   * - l'accesso al foglio aggiornamenti
   * - il conteggio delle elaborazioni effettuate
   * - il conteggio degli aggiornamenti effettuati (=0)
   */
  let ctx = null;
  try {
    ctx = generaContesto();
  } catch (e) {
    console.error("Errore critico nella generazione del contesto");
    throw (e);
  }
  ctx.conteggioElaborazioni = 0;
  ctx.conteggioAggiornamenti = 0;
  
  // Genera l'array delle attività presenti solo nel foglio di gestione (che 
  //sono da eliminare)
  const attivitaMaster = ctx.datiMaster.slice(ctx.coordAttivitaMaster.riga + 1).map(riga => riga[ctx.coordAttivitaMaster.colonna]);
  const indiciOrfani = ctx.datiParametri
    .slice(ctx.coordAttivitaParametri.riga + 1) // elimina le righe prima delle intestazioni nei parametri
    .map((riga, idx) => (
      { 
        idx: ctx.coordAttivitaParametri.riga + 1 + idx, 
        val: riga[ctx.coordAttivitaParametri.colonna] 
      }
    )) // costruisce un dizionario da indice a nome attività
    .filter(item => !attivitaMaster.includes(item.val)) // trova gli elementi con il nome attività non presente nel master
    .map(item => item.idx); // costruisce l'array con i soli indici
  // Rimuove le righe non presenti nel master partendo dall'ultima, altrimenti gli indici dovrebbero scorrere in alto
  console.log("Identificati " + indiciOrfani.length + " attività non corrispondenti a gite nel master")
  indiciOrfani
    .sort((a, b) => b - a)
    .forEach(i => cleanUpByIndex(i, ctx));

  // Legge l'ultima riga dell'array del foglio master (0-based)
  // salvata nell'esecuzione precedente. 
  // Se indefinita, parte dalla riga successiva all'intestazione
  console.log(PropertiesService.getScriptProperties().getProperties());
  const ultimaRigaSalvataStringa = props.getProperty('ULTIMA_RIGA');
  // Converte in intero e verifica che sia un numero valido maggiore di 0
  const parsedRiga = parseInt(ultimaRigaSalvataStringa, 10);
  let ultimaRigaSalvata = ( !isNaN(parsedRiga) && parsedRiga >= ctx.coordAttivitaMaster.riga ) ? parsedRiga : ctx.coordAttivitaMaster.riga;
  var i = ultimaRigaSalvata + 1;
  //var i = 7; // Prima riga del foglio, riga 8
  // ============================
  // ATTENZIONE: QUI GLI INDICI DELLE RIGHE SONO QUELLI 0-BASED DELL'ARRAY. LA RIGA 1-BASED NEL FOGLIO SI OTTIENE AGGIUNGENDO 1
  // ============================
  while (true) {
    console.log("==== Elaboro la riga " + (i + 1) + " nel foglio Master"); // Stampa il n. di riga 1-based del foglio
    console.log("  Estraggo la riga del Master come dizionario")
    ctx.masterRow = {
      "content": getRowAsDictionaryFast(ctx.datiMaster, ctx.coordAttivitaMaster, i),
      "index": i
    }
    ctx.nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
    // Se il nome dell'attività nel master è definito elabora la riga
    if ( ctx.nomeAttivita ) {
      console.log("  Nome dell'attività: " + ctx.nomeAttivita);
      console.log("  Calcolo o genero la riga corrispondente nei parametri");
      let indiceRigaParametri = ctx.datiParametri.findIndex(row => row[ctx.coordAttivitaParametri.colonna] === ctx.nomeAttivita);
      // Se la riga non esiste la crea
      if (indiceRigaParametri === -1) {
        console.log("  ➕ La riga non esiste, quindi la creo");
        const numCols = ctx.datiParametri[ctx.coordAttivitaParametri.riga].length;
        // Costruisce una riga della lunghezza giusta e inserisce il campo relativo al nome dell'attività
        const nuovaRiga = Array.from({ length: numCols }, (_, index) => index === ctx.coordAttivitaParametri.colonna ? ctx.nomeAttivita : "");
        ctx.datiParametri.push(nuovaRiga);
        indiceRigaParametri = ctx.datiParametri.length - 1;
      }
      // Integrazione del contenuto della riga nel contesto: dizionario del contenuto e indice
      ctx.parameterRow = {
        "content": getRowAsDictionaryFast(ctx.datiParametri, ctx.coordAttivitaParametri, indiceRigaParametri),
        "index": indiceRigaParametri
      }
      // Sincronizzazione del contenuto relativo ad una attività sul master
      // con la riga corrispondente nel foglio dei parametri.
      try {
      sincronizzaAttivita(ctx);
      } catch (err) {
        console.error(`  Errore nella gestione della riga ${i+1} del foglio master: ${ctx.nomeAttivita}: ${err.message}`);
      }
    } else {
      console.log("\"" + CONFIG.COL_NOME_ATTIVITA + "\" non definita nella riga " + ( i + 1 ));
    }
    // Se ho raggiunto l'ultima riga imposto l'ultima riga processata alla riga
    // di intestazione (pronta per essere incrementata e processare la prima
    // effettiva) e interrompo il ciclo
    if (i === ctx.datiMaster.length - 1) {
      console.log("📍 INTERRUZIONE: Ho raggiunto l'ultima riga");
      props.setProperty('ULTIMA_RIGA', ctx.coordAttivitaMaster.riga);
      break;
    }
    // Calcolo tempo di esecuzione ed interruzione al timeout
    elapsedTimeSeconds = (new Date().getTime() - startTime) / 1000;
    // Se timeout riporto la scansione alla prima riga e interrompo il ciclo
    if (elapsedTimeSeconds > tempoLimiteSecondi) {
      console.log("⏱️ INTERRUZIONE: Ho raggiunto il tempo limite di " + tempoLimiteSecondi.toFixed(1) + "s. Tempo di elaborazione " + elapsedTimeSeconds.toFixed(1) + "s");
      props.setProperty('ULTIMA_RIGA', i);
      break;
    }
    // Preparaze della prossima iterazione
    i = i + 1;
  }
  console.log("📊 Riepilogo Batch: Eseguiti " + ctx.conteggioAggiornamenti + " aggiornamenti e " + ctx.conteggioElaborazioni + " scansioni in " + elapsedTimeSeconds.toFixed(1) + "s");
}

/**
 * Crea un contesto con i due fogli ed il loro contenuto
 * 
 * @return {Object} L'oggetto contesto con i soli fogli.
 * 
 * Genera eccezione se il foglio non esiste o se non riesce a leggere i dati
 */
function generaContesto() {
  const ctx = {}; // il contesto che sarà restituito come valore
  // Apre il file master
  console.log("Acquisisco il contenuto dello spreadsheet master")
  ctx.sheetMaster = null;
  try {
    ctx.sheetMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID).getSheetByName(CONFIG.MASTER_SHEET_NAME);
  } catch (e) {
    console.error("❌ Errore nell'apertura del foglio master " + CONFIG.MASTER_SHEET_NAME + " nel file " +  CONFIG.MASTER_SPREADSHEET_ID);
    throw e;
  }
  // Scarica i dati dal master
  ctx.datiMaster = null;
  try {
    ctx.datiMaster = ctx.sheetMaster.getDataRange().getValues();
  } catch (e) {
    console.error("❌ Errore nell'acquisizine dei dati dal foglio master");
    throw e;
  }
  // Calcola le coordinate dell'intestazione
  ctx.coordAttivitaMaster = localizzaNomeAttivita(ctx.datiMaster);
  if ( ctx.coordAttivitaMaster === null ) {
    console.error("Non trovo la colonna intestata " + CONFIG.COL_NOME_ATTIVITA + " nel foglio master");
    throw new Error("Non trovo la colonna intestata " + CONFIG.COL_NOME_ATTIVITA + " nel foglio master");
  }
  
  // Recupera i dati nello sheet dei parametri
  console.log("Acquisisco il contenuto del foglio dei parametri nello spreadsheet locale")
  ctx.sheetParametri = null;
  try {
    ctx.sheetParametri = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
  } catch (e) {
    console.error("❌ Errore nell'apertura del foglio di gestione " + CONFIG.SHEET_PARAMETRI);
    throw e;
  }
  ctx.datiParametri = null;
  try {
    ctx.datiParametri = ctx.sheetParametri.getDataRange().getValues();
  } catch (e) {
    console.error("❌ Errore nell'acquisizine dei dati dal foglio master");
    throw e;
  }
  // Calcola le coordinate dell'intestazione
  ctx.coordAttivitaParametri = localizzaNomeAttivita(ctx.datiParametri);
  if ( ctx.coordAttivitaParametri === null ) {
    console.error("Non trovo la colonna intestata " + CONFIG.COL_NOME_ATTIVITA + " nel foglio parametri");
    throw new Error("Non trovo la colonna intestata " + CONFIG.COL_NOME_ATTIVITA + " nel foglio parametri");
  }

  return ctx;
}

/**
 * Cerca la riga delle intestazioni delle colonne nell'array corrispondente al foglio master. La
 * riga cercata è quella che contiene la riga con la stringa di intestazione del nome dell'attività.
 * Restituisce le coordinate di tale cella se la trova, altrimenti 'null'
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
    console.log("❌ Non trovo la riga delle intestazioni nel foglio master");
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
  // if (!dati[k] || !dati[k][coordAttivita.colonna] || String(dati[k][coordAttivita.colonna]).trim() === "") {
  //  return null;
  // }
  const headers = dati[coordAttivita.riga];
  const rowValues = dati[k];
  const rowDict = headers.reduce((acc, header, index) => {
    acc[normalizzaStringa(header)] = rowValues[index] !== undefined ? rowValues[index] : "";
    return acc;
  }, {});
  return rowDict;
};

/**
 * Rimozione delle righe nell'array di gestione che hanno il nome dell'attività non presente 
 * nell'array master.
 * - Genera array delle righe orfane nel foglio dei parametri
 * - Scandisce dall'ultimo a primo (per non interferire con l'ordinamento) applicando la cleanp by index 
 */
function rimuoviOrfani(ctx) {
  // Step 1: Genera l'array delle attività presenti solo nel foglio di gestione (che sono da eliminare)
  const attivitaMaster = ctx.datiMaster.slice(ctx.coordAttivitaMaster.riga + 1).map(riga => riga[ctx.coordAttivitaMaster.colonna]);
  const indiciOrfani = ctx.datiParametri
  .map((riga, idx) => ({ idx, val: riga[ctx.coordAttivitaParametri.colonna] })) // costruisce un dizionario da indice a nome attività
  .filter(item => ( item.idx >= ctx.coordAttivitaMaster.riga ) && !attivitaMaster.includes(item.val)) // trova gli elementi con il nome attività non presente nel master
  .map(item => item.idx); // costruisce l'array con i soli indici
  // Step 2: Rimuove le righe non presenti nel master partendo dall'ultima, altrimenti gli indici dovrebbero scorrere in alto
  console.log("Identificati " + indiciOrfani.length + " attività non corrispondenti a gite nel master")
  indiciOrfani
  .sort((a, b) => b - a)
  .forEach(i => cleanUpByIndex(i, ctx));
}