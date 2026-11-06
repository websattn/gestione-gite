/**
 * ===================================================
 */


function generaLocandina(ctx, parameterRowIndex) {

  // Estrazione nome attività
  var nomeAttivita = ctx.rowDictionary[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  Logger.log("=== AVVIO GENERAZIONE LOCANDINA: " + nomeAttivita + " ===");

  try {
    // 1. Recupero esplicito dei dizionari dai fogli parametri e master
    var parameterRowDictionary = getRowAsDictionary(ctx.sheetParametri, parameterRowIndex);
    var masterRow = getRowAsDictionaryByName(ctx.sheetMaster, nomeAttivita);

    // 2. Creazione del nome file con timestamp
    var prefissoData = ottieniPrefissoData(masterRow.content["data"]);
    var nomeFilePdf = prefissoData + "_" + nomeAttivita + " - Locandina.pdf";

    // 3. Iniezione sezione aggiornamenti nel master
    masterRow.content["sezione_aggiornamenti"] = compilaSezioneAggiornamenti(nomeAttivita);

    // 4. Generazione e salvataggio PDF su Drive
    var pdfUrl = compilaESalvaPdfLocandina(masterRow.content, parameterRowDictionary, nomeFilePdf);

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
}

