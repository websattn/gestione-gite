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
function sincronizzaBatchMaster(maxAggiornamentiPesanti, tempoLimiteSecondi) {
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
    Logger.log("❌ Impossibile trovare la riga delle intestazioni (manca 'Nome attività') nel Master.");
    return;
  }

  var idxNomeAttivita = headers.map(function(cell) { 
    return normalizzaStringa(cell); 
  }).indexOf(targetCercato);

  var aggiornamentiPesantiEffettivati = 0;
  var elaborazioniLeggereEffettuate = 0;

  // 3. Cicla partendo strettamente dalla riga successiva all'intestazione
  for (var i = headerRowIndex + 1; i < datiMaster.length; i++) {
    // Controllo timeout di sicurezza globale (evita il limite dei 6 minuti di Apps Script)
    var elapsedTimeSeconds = (new Date().getTime() - startTime) / 1000;
    if (elapsedTimeSeconds > tempoLimiteSecondi) {
      Logger.log("⏱️ Tempo limite di sicurezza raggiunto (" + elapsedTimeSeconds.toFixed(1) + "s). Interruzione batch.");
      break;
    }

    var riga = datiMaster[i];
    var nomeAttivita = riga[idxNomeAttivita] ? String(riga[idxNomeAttivita]).trim() : "";
    
    if (!nomeAttivita) {
      continue; // Salta le righe vuote nel mezzo
    }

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
  }

  Logger.log("📊 Riepilogo Batch: Eseguite " + aggiornamentiPesantiEffettivati + " pesanti e " + elaborazioniLeggereEffettuate + " leggere.");
}