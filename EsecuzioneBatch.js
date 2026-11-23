/**
 * Crea un contesto leggero contenente esclusivamente le tre handle dei fogli 
 * di lavoro necessari: Master, Parametri e Aggiornamenti.
 * 
 * @return {Object} L'oggetto contesto con i soli fogli.
 */
function generaContesto() {
  // 1. Foglio Master (esterno, basato su ID)
  var sheetMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID).getSheetByName("Master") 
                    || SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID).getSheets()[0];
  
  // 2. Fogli locali del file attivo
  var ssActive = SpreadsheetApp.getActiveSpreadsheet();
  
  var nomeSheetParametri = (typeof CONFIG !== 'undefined' && CONFIG.SHEET_PARAMETRI) ? CONFIG.SHEET_PARAMETRI : "Parametri";
  var nomeSheetAggiornamenti = (typeof CONFIG !== 'undefined' && CONFIG.SHEET_AGGIORNAMENTI) ? CONFIG.SHEET_AGGIORNAMENTI : "Aggiornamenti";
  
  var sheetParametri = ssActive.getSheetByName(nomeSheetParametri);
  var sheetAggiornamenti = ssActive.getSheetByName(nomeSheetAggiornamenti);
  
  // Controlli di integrità essenziali
  if (!sheetParametri) {
    throw new Error("❌ Impossibile trovare il foglio '" + nomeSheetParametri + "'.");
  }
  if (!sheetAggiornamenti) {
    throw new Error("❌ Impossibile trovare il foglio '" + nomeSheetAggiornamenti + "'.");
  }

  return {
    sheetMaster: sheetMaster,
    sheetParametri: sheetParametri,
    sheetAggiornamenti: sheetAggiornamenti,
    conteggioElaborazioni: 0,
    conteggioAggiornamenti: 0
  };
}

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
  const ctx = generaContesto();

  // 2. Fogli locali del file attivo
  console.log("Acquisisco come array il foglio locale e il foglio master")
  try {
    // var sheetMaster = SpreadsheetApp.openById(CONFIG.MASTER_SPREADSHEET_ID).getSheetByName(CONFIG.MASTER_SHEET_NAME);
    var datiMaster = ctx.sheetMaster.getDataRange().getValues();
    // var sheetParametri = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
    var datiParametri = ctx.sheetParametri.getDataRange().getValues();
  } catch {
    console.log("❌ Non riesco ad acquisire il foglio locale o il foglio master")
    return;
  }

  // ============================
  // ATTENZIONE: QUI LE RIGHE SONO QUELLE 0-BASED DELL'ARRAY. LA RIGA 1-BASED NEL FOGLIO SI OTTIENE AGGIUNGENDO 1
  // ============================
  console.log("Acquisisco le coordinate della cella \"" + CONFIG.COL_NOME_ATTIVITA + "\" nell'intestazione dei due array");
  const coordAttivitaMaster = localizzaNomeAttivita(datiMaster);
  const coordAttivitaParametri = localizzaNomeAttivita(datiParametri);

  // 3. Genera l'array delle attività presenti solo nel foglio di gestione (che sono da eliminare)
  const attivitaMaster = datiMaster.slice(coordAttivitaMaster.riga + 1).map(riga => riga[coordAttivitaMaster.colonna]);
  const indiciOrfani = datiParametri
  .map((riga, idx) => ({ idx, val: riga[coordAttivitaParametri.colonna] })) // costruisce un dizionario da indice a nome attività
  .filter(item => ( item.idx >= coordAttivitaMaster.riga ) && !attivitaMaster.includes(item.val)) // trova gli elementi con il nome attività non presente nel master
  .map(item => item.idx); // costruisce l'array con i soli indici
  // Rimuove le righe non presenti nel master partendo dall'ultima, altrimenti gli indici dovrebbero scorrere in alto
  console.log("Identificati " + indiciOrfani.length + " attività non corrispondenti a gite nel master")
  indiciOrfani
  .sort((a, b) => b - a)
  .forEach(i => cleanUpByIndex(i, ctx, datiParametri));

  // Legge l'ultima riga salvata nell'esecuzione precedente 
  // Se indefinita, parte dalla riga successiva all'intestazione)
  const ultimaRigaSalvataStringa = props.getProperty('ULTIMA_RIGA');
  // Converte in intero e verifica che sia un numero valido maggiore di 0
  const parsedRiga = parseInt(ultimaRigaSalvataStringa, 10);
  let ultimaRigaSalvata = ( !isNaN(parsedRiga) && parsedRiga >= coordAttivitaMaster.riga ) ? parsedRiga : coordAttivitaMaster.riga;
  // 3. Cicla su righe successive a partire da quella successiva all'ultima salvata
  //  for (var i = coordAttivitaMaster.riga + 1; i < datiMaster.length; i++) {
  var i = ultimaRigaSalvata + 1;
  //var i = 7; // Prima riga del foglio, riga 8
  while (true) {
    console.log("==== Elaboro la riga " + (i + 1) + " nel foglio Master");
    console.log("  Estraggo la riga del Master come dizionario")
    ctx.masterRow = {
      "content": getRowAsDictionaryFast(datiMaster, coordAttivitaMaster, i),
      "index": i
    }
    const nomeAttivita = datiMaster[i][coordAttivitaMaster.colonna];
    // Se il nome dell'attività è definito elabora la riga
    if ( nomeAttivita ) {
      console.log("  Nome dell'attività: " + nomeAttivita);
      ctx.nomeAttivita = nomeAttivita;
      console.log("  Calcolo la riga corrispondente nei parametri");
      let indiceRigaParametri = datiParametri.findIndex(row => row[coordAttivitaParametri.colonna] === nomeAttivita);
      // Se la riga non esiste la crea
      if (indiceRigaParametri === -1) {
        console.log("  La riga non esiste, quindi la creo");
        const numCols = datiParametri[coordAttivitaParametri.riga].length;
        const nuovaRiga = Array.from({ length: numCols }, (_, index) => index === coordAttivitaParametri.colonna ? nomeAttivita : "");
        // Qui non è necessario sincronizzare il foglio "Parametri", la riga resta solo nell'array interno
        datiParametri.push(nuovaRiga);
        indiceRigaParametri = datiParametri.length - 1;
      }
      ctx.parameterRow = {
        "content": getRowAsDictionaryFast(datiParametri, coordAttivitaParametri, indiceRigaParametri),
        "index": indiceRigaParametri
      }

      /**
       * Esecuzione della sincronizzazione del contenuto relativo ad una attività sul master
       * con la riga corrispondente nel foglio dei parametri. Se la riga corrispondente non esiste
       * ancora viene creatia. Eventuali variazioni dei campi del master portano al ricalcolo
       * della locandina e altre sincronizzazioni.
       */
      sincronizzaAttivita(ctx);
    } else {
      console.log("\"" + CONFIG.COL_NOME_ATTIVITA + "\" non definita nella riga " + ( i + 1 ));
    }
    i = i + 1;
    if (i === datiMaster.length) {
      console.log("📍 INTERRUZIONE: Ho raggiunto l'ultima riga");
      i = coordAttivitaMaster.riga;
      props.setProperty('ULTIMA_RIGA', i.toString());
      break;
    }
    // Calcolo tempo di esecuzione ed interruzzione al timeout
    elapsedTimeSeconds = (new Date().getTime() - startTime) / 1000;
    if (elapsedTimeSeconds > tempoLimiteSecondi) {
      console.log("⏱️ INTERRUZIONE: Ho raggiunto il tempo limite di " + tempoLimiteSecondi.toFixed(1) + "s. Tempo di elaborazione " + elapsedTimeSeconds.toFixed(1) + "s");
      props.setProperty('ULTIMA_RIGA', i.toString());
      break;
    }
  }
  console.log("📊 Riepilogo Batch: Eseguiti " + ctx.conteggioAggiornamenti + " aggiornamenti e " + ctx.conteggioElaborazioni + " scansioni in " + elapsedTimeSeconds.toFixed(1) + "s");
}

