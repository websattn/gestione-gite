function generaLocandina(ctx) {
  /**
   * Genera la locandina in PDF per una specifica attività, unendo i dati Master e Parametri,
   * integrando la telescrivente degli aggiornamenti e la gestione automatica dei blocchi visibili/nascosti.
   * 
   * @param {string} nomeAttivita - Il nome dell'attività da processare.
   * @return {string|null} L'URL del file PDF generato su Google Drive.
   */

  /** 
   * ==========================================
   * 1. GENERAZIONE SEZIONE AGGIORNAMENTI (Telescrivente)
   * ==========================================
   */
  function compilaSezioneAggiornamenti(nomeAttivita) {
    const listaAggiornamenti = getAggiornamentiPerAttivita(nomeAttivita);
    if (!listaAggiornamenti || listaAggiornamenti.length === 0) return "";

    var html = '<div style="margin-top: 20px; border: 2px solid #2980b9; padding: 12px; background-color: #fcfcfc; font-family: monospace; border-radius: 6px;">';
    html += '<div style="font-weight: bold; font-size: 13px; text-transform: uppercase; border-bottom: 2px solid #2980b9; padding-bottom: 6px; margin-bottom: 8px; letter-spacing: 1px; color: #2980b9;">>>> AGGIORNAMENTI & VARIAZIONI ESCURSIONE >>></div>';

    for (let a = 0; a < listaAggiornamenti.length; a++) {
      const agg = listaAggiornamenti[a];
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
  function generaPdf(ctx, newMasterRow) {
    /**
     * Unisce i dizionari del Master e dei Parametri, sostituisce i tag nel template HTML
     * e gestisce la visibilità dei blocchi rimuovendo la classe 'hidden' dove il dato è presente.
     *
     * @param {string} htmlContent - Il testo HTML grezzo letto dal template.
     * @param {Object} masterRow - Dizionario con i dati provenienti dal foglio Master.
     * @param {Object} parameterRow - Dizionario con i dati provenienti dal foglio Parametri.
     * @return {string} Il codice HTML popolato e ripulito.
     */
    function applicaDizionarioAutomatico(ctx, newMasterRow, htmlContent) {
      // 1. Uniamo i dizionari di dati
      const dati = { ...newMasterRow, ...ctx.parameterRow.content };
      console.log("      Formattazione user-frienly delle date");
      // Sostituzione delle date grezze con date formattate
      const test = Object.entries(dati);
      const datiConOraFormattata = Object.fromEntries(
        Object.entries(dati).map(([chiave, valore]) => {
          // 1. Gestione della data semplice
          if (chiave === "data") {
            return [chiave, formattaData(valore)];
          }
          // 2. Gestione delle date con ora
          if (chiave.startsWith("apertura_soci_")) {
            return [chiave, formattaDataOra(valore)];
          }
          return [chiave, valore];
        })
      );
      // 2. Iterazione principale per la sostituzione e sblocco
      console.log("      Sostituzione dei valori ai tag nel template");
      for (let chiave in datiConOraFormattata) {
        // Il nome del tag nel template è costruito con il nome della colonnanormalizzato
        // racchiuso tra due parentesi graffe
        // SCELTA INFELICE, se poi deve essere inserito in una regexp, dove { } hanno significati specifici
        const tagName = "{{" + chiave + "}}";
        const valoreFinal = datiConOraFormattata[chiave];
        // Se il campo ha un valore, rimuoviamo in modo sicuro la classe 'hidden' dal div circostante
        if (valoreFinal !== "") {
          // Questo fa match con il div che contiene il tag in modo OSCURO
          // Da rifare con HtmlService
          // Il replace serve a fare escape di ogni carattere speciale per regexp (ad es. { e })
          var patternDivSicuro = new RegExp("(<div\\b[^>]*class=['\"][^'\"]*\\bhidden\\b[^'\"]*['\"][^>]*)>([^<]*(?:<(?!\\/div\\b)[^<]*)*?" +
            tagName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&') + "(?:[^<]*(?:<(?!\\/div\\b)[^<]*)*?)*)<\\/div>", "gi");
          // poco utile
          if (patternDivSicuro.test(htmlContent)) {
            // Logger.log("Sblocco sicuro DIV per la chiave: " + chiaveNorm);
            // questo rimuove la parola "hidden" con un callback
            htmlContent = htmlContent.replace(patternDivSicuro, function (match, attrApertura, contenutoInterno) {
              var attrPuliti = attrApertura.replace(/\bhidden\b/g, "").replace(/\s+/g, " ");
              return "<div" + attrPuliti + ">" + contenutoInterno + "</div>";
            });
          }
        }
        // Sostituisce il tag con il valore associato alla chiave
        htmlContent = htmlContent.replace(new RegExp(tagName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valoreFinal);
        //htmlContent = htmlContent.replace(new RegExp(tagName2.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valoreFinal);
      }
      // Pulizia finale di eventuali tag orfani
      htmlContent = htmlContent.replace(/\{\{\s*[a-z0-9_]+\s*\}\}/gi, "");
      return htmlContent;
    }

    console.info("      Acquisizione del template")
    const templateFile = DriveApp.getFileById(CONFIG.TEMPLATE_HTML_ID);
    const htmlTemplate = templateFile.getBlob().getDataAsString();
    // Applica le sostituzioni e pulisce i tag hidden

    console.log("    Generazione della locandina dai dati negli array del master e dei parametri");
    const htmlCompilato = applicaDizionarioAutomatico(ctx, newMasterRow, htmlTemplate);
    console.log("      Generazione della locandina completata (HTML)");
    // Crea blob html
    const blobHtml = Utilities.newBlob(htmlCompilato, 'text/html', 'temp_locandina.html');
    // Crea il nome file con timestamp
    console.log("      Generazione nome file con timestamp");
    const prefissoData = ottieniPrefissoData(ctx.masterRow.content[normalizzaStringa(CONFIG.COL_DATA)]);
    const nomeFilePdf = prefissoData + "_" + nomeAttivita + " - Locandina.pdf";
    // Converte il blob html in pdf
    console.log("      Conversione in pdf")
    const pdfBlob = blobHtml.getAs('application/pdf').setName(nomeFilePdf);
    console.log("      Rimuove le copie obsolete")
    // Cerca i file col vecchio nome e li rimuove
    const targetFolder = DriveApp.getFolderById(CONFIG.FOLDER_PDF_ID);
    const existingFiles = targetFolder.getFilesByName(nomeFilePdf);
    while (existingFiles.hasNext()) {
      existingFiles.next().setTrashed(true);
    }
    // Crea il nuovo pdf e lo rende leggibile a tutti
    console.log("      crea il nuovo file e lo rende pubblico")
    const pdfFile = targetFolder.createFile(pdfBlob);
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    // Restituisce la URL del file
    return pdfFile.getUrl();
  }

  // Estrazione nome attività
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  try {
    // Creazione riga master con sezione aggiornamenti
    const newMasterRow = {
      ...ctx.masterRow.content,
      "sezione_aggiornamenti": compilaSezioneAggiornamenti(nomeAttivita)
    }
    // Generazione e salvataggio PDF su Drive
    const pdfUrl = generaPdf(ctx, newMasterRow);
    ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_LOCANDINA)] = pdfUrl;
    // Necessario sincronizzare perchè viene sempre creata una nuova locandina, e la precedente è distrutta
    syncParameterRow(ctx.sheetParametri, ctx.parameterRow);
  
    console.info("    ✔️ La locandina è stata creata con successo");
    return pdfUrl;
  } catch (err) {
    console.error("    ERRORE in generaLocandinaPerAttivita: " + err.message);
    return null;
  }
}

