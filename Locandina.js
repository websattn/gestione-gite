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
  function generaPdf(ctx) {
    // Creazione dizionario completo
    const dati = {
      ...ctx.masterRow.content,
      ...ctx.parameterRow.content,
      "sezione_aggiornamenti": compilaSezioneAggiornamenti(ctx.nomeAttivita)
    }
    /*
    console.info("      Acquisizione del template")
    const templateFile = DriveApp.getFileById(CONFIG.TEMPLATE_HTML_ID);
    const ctx.locandina = templateFile.getBlob().getDataAsString(); */
    console.log("    Generazione della locandina dai dati negli array del master e dei parametri");
    // Integra la descrizione troppo succinta tramite AI
    applicaGenerazioneIaADati(dati, ctx);
    // Applica le sostituzioni
    const htmlCompilato = sostituzioneTag(dati, ctx.templateLocandina);
    console.log("      Generazione della locandina completata (HTML)");
    // Crea blob html
    const blobHtml = Utilities.newBlob(htmlCompilato, 'text/html', 'temp_locandina.html');
    // Crea il nome file con timestamp
    console.log("      Generazione nome file con timestamp");
    const prefissoData = ottieniPrefissoData(ctx.parameterRow.content[normalizzaStringa(CONFIG.COL_DATA)]);
    const nomeFilePdf = prefissoData + "_" + ctx.nomeAttivita + " - Locandina.pdf";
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
    console.log("      Crea il nuovo file e lo rende pubblico")
    const pdfFile = targetFolder.createFile(pdfBlob);
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    // Restituisce la URL del file
    return pdfFile.getUrl();
  }

  // Estrazione nome attività
  const nomeAttivita = ctx.masterRow.content[normalizzaStringa(CONFIG.COL_NOME_ATTIVITA)];
  try {
    // Generazione e salvataggio PDF su Drive
    const pdfUrl = generaPdf(ctx);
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


/* 
  function sostituzioneTag(dati, template) {
  console.log("      Sostituzione dei valori ai tag nel template");
  for (let chiave in dati) {
    // Il nome del tag nel template è costruito con il nome della colonnanormalizzato
    // racchiuso tra due parentesi graffe
    // SCELTA INFELICE, se poi deve essere inserito in una regexp, dove { } hanno significati specifici
    const tagName = "{{" + chiave + "}}";
    var valore;
    if (chiave === normalizzaStringa(CONFIG.COL_DATA)) {
      if ( ! dati[normalizzaStringa(CONFIG.COL_DATA2)] ) {
        valore = formattaData(dati[chiave]);
      } else {
        valore = `Dal ${formattaData(dati[chiave])} al ${formattaData(dati[normalizzaStringa(CONFIG.COL_DATA2)])}`;
      }
    } else {
      valore = dati[chiave];
    }
    // Se il campo ha un valore, rimuoviamo in modo sicuro la classe 'hidden' dal div circostante
    if (valore !== "") {
      // Questo fa match con il div che contiene il tag in modo OSCURO
      // Da rifare con HtmlService
      // Il replace serve a fare escape di ogni carattere speciale per regexp (ad es. { e })
      var patternDivSicuro = new RegExp("(<div\\b[^>]*class=['\"][^'\"]*\\bhidden\\b[^'\"]*['\"][^>]*)>([^<]*(?:<(?!\\/div\\b)[^<]*)*?" +
        tagName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&') + "(?:[^<]*(?:<(?!\\/div\\b)[^<]*)*?)*)<\\/div>", "gi");
      // poco utile
      if (patternDivSicuro.test(template)) {
        // Logger.log("Sblocco sicuro DIV per la chiave: " + chiaveNorm);
        // questo rimuove la parola "hidden" con un callback
        template = template.replace(patternDivSicuro, function (match, attrApertura, contenutoInterno) {
          var attrPuliti = attrApertura.replace(/\bhidden\b/g, "").replace(/\s+/g, " ");
          return "<div" + attrPuliti + ">" + contenutoInterno + "</div>";
        });
      }
    }
    // Sostituisce il tag con il valore associato alla chiave
    template = template.replace(new RegExp(tagName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valore);
    //htmlContent = htmlContent.replace(new RegExp(tagName2.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&'), 'g'), valoreFinal);
  }
  // Pulizia finale di eventuali tag orfani
  template = template.replace(/\{\{\s*[a-z0-9_]+\s*\}\}/gi, "");
  return template;
}
*/

const TAG_PREFIX = "TAG_";
const TAGGED_CLASS = "tagged";

/**
 * Verifica se un carattere appartiene a una chiave normalizzata valida (a-z, 0-9, _).
 * @param {string} ch - Singolo carattere da verificare.
 * @return {boolean} True se il carattere è valido per il nome chiave.
 */
function isCarattereChiave(ch) {
  if (!ch || ch.length !== 1) return false;
  const code = ch.charCodeAt(0);
  const isLower = code >= 97 && code <= 122; // a-z
  const isDigit = code >= 48 && code <= 57;  // 0-9
  const isUnderscore = code === 95;          // _
  return isLower || isDigit || isUnderscore;
}

/**
 * Legge un token TAG_<chiave> a partire dall'indice di inizio del prefisso.
 * @param {string} testo - Stringa in cui cercare il tag.
 * @param {number} tagStart - Indice di partenza del prefisso.
 * @param {string} [prefix=TAG_PREFIX] - Prefisso identificativo del tag.
 * @return {{chiave: string, token: string, start: number, end: number}|null} Oggetto tag o null.
 */
function leggiTagDaPosizione(testo, tagStart, prefix = TAG_PREFIX) {
  if (testo.indexOf(prefix, tagStart) !== tagStart) return null;

  const keyStart = tagStart + prefix.length;
  let keyEnd = keyStart;

  while (keyEnd < testo.length && isCarattereChiave(testo[keyEnd])) {
    keyEnd++;
  }

  if (keyEnd === keyStart) return null;

  return {
    chiave: testo.slice(keyStart, keyEnd),
    token: testo.slice(tagStart, keyEnd),
    start: tagStart,
    end: keyEnd
  };
}

/**
 * Estrae tutti i tag TAG_<chiave> presenti in una porzione di testo.
 * @param {string} porzione - Porzione di HTML o testo da ispezionare.
 * @param {string} [prefix=TAG_PREFIX] - Prefisso identificativo del tag.
 * @return {Array<{chiave: string, token: string, start: number, end: number}>} Elenco dei tag trovati.
 */
function estraiTagInPorzione(porzione, prefix = TAG_PREFIX) {
  const trovati = [];
  let pos = 0;

  while (pos < porzione.length) {
    const idx = porzione.indexOf(prefix, pos);
    if (idx === -1) break;

    const tag = leggiTagDaPosizione(porzione, idx, prefix);
    if (tag) {
      trovati.push(tag);
      pos = tag.end;
    } else {
      pos = idx + prefix.length;
    }
  }

  return trovati;
}

/**
 * Sostituisce tutte le occorrenze esatte di una sottostringa tramite indexOf e slice.
 * @param {string} testo - Testo sorgente.
 * @param {string} cerca - Sottostringa esatta da sostituire.
 * @param {string} sostituisciCon - Stringa sostitutiva.
 * @return {string} Testo aggiornato.
 */
function rimpiazzaTutti(testo, cerca, sostituisciCon) {
  if (!cerca) return testo;
  let risultato = "";
  let pos = 0;
  let idx = testo.indexOf(cerca, pos);

  while (idx !== -1) {
    risultato += testo.slice(pos, idx) + sostituisciCon;
    pos = idx + cerca.length;
    idx = testo.indexOf(cerca, pos);
  }

  return risultato + testo.slice(pos);
}

/**
 * Costruisce il valore testuale associato a una chiave, gestendo la data singola o l'intervallo dal/al.
 * @param {Object<string, *>} dati - Mappa chiave-valore dei dati normalizzati.
 * @param {string} chiave - Chiave normalizzata da valutare.
 * @return {string} Valore formattato oppure stringa vuota se non valorizzato.
 */
function costruisciValoreChiave(dati, chiave) {
  const colData1 = normalizzaStringa(CONFIG.COL_DATA);
  const colData2 = normalizzaStringa(CONFIG.COL_DATA2);

  if (chiave === colData1) {
    const d1 = dati[colData1];
    const d2 = dati[colData2];
    if (!d1 && d1 !== 0) return "";
    if (!d2) {
      return formattaData(d1);
    }
    return `Dal ${formattaData(d1)} al ${formattaData(d2)}`;
  }

  const val = dati[chiave];
  if (val === undefined || val === null) return "";
  const str = String(val);
  return str.trim() === "" ? "" : str;
}

/**
 * Verifica se l'indice corrisponde all'inizio di un tag di apertura <div ...>.
 * @param {string} html - Contenuto HTML.
 * @param {number} idx - Indice da controllare.
 * @return {boolean} True se idx apre un tag div.
 */
function isAperturaDivValida(html, idx) {
  if (html.slice(idx, idx + 4).toLowerCase() !== "<div") return false;
  const nextChar = html[idx + 4];
  return (
    nextChar === ">" ||
    nextChar === " " ||
    nextChar === "\n" ||
    nextChar === "\r" ||
    nextChar === "\t"
  );
}

/**
 * Estrae il valore dell'attributo class da un tag di apertura <div ...>.
 * @param {string} openTag - Stringa completa del tag <div ...>.
 * @return {string} Valore dell'attributo class, oppure stringa vuota.
 */
function estraiClasseDaOpenTag(openTag) {
  const lower = openTag.toLowerCase();
  const classIdx = lower.indexOf("class");
  if (classIdx === -1) return "";

  let eqIdx = classIdx + 5;
  while (eqIdx < openTag.length && (openTag[eqIdx] === " " || openTag[eqIdx] === "\t")) {
    eqIdx++;
  }
  if (openTag[eqIdx] !== "=") return "";

  let valStart = eqIdx + 1;
  while (valStart < openTag.length && (openTag[valStart] === " " || openTag[valStart] === "\t")) {
    valStart++;
  }

  const quote = openTag[valStart];
  if (quote !== '"' && quote !== "'") return "";

  const valEnd = openTag.indexOf(quote, valStart + 1);
  if (valEnd === -1) return "";

  return openTag.slice(valStart + 1, valEnd);
}

/**
 * Verifica se una stringa di classi contiene la classe esatta targetClass.
 * @param {string} classAttr - Contenuto dell'attributo class.
 * @param {string} targetClass - Classe da cercare.
 * @return {boolean} True se targetClass è presente come token separato da spazi.
 */
function haClasseEsatta(classAttr, targetClass) {
  if (!classAttr || !targetClass) return false;
  const parti = classAttr.split(/\s+/);
  for (let i = 0; i < parti.length; i++) {
    if (parti[i] === targetClass) return true;
  }
  return false;
}

/**
 * Trova l'indice subito successivo alla chiusura </div> corrispondente a un <div di apertura.
 * @param {string} html - Contenuto HTML.
 * @param {number} divStart - Indice di inizio del tag <div di apertura.
 * @return {number} Indice subito dopo </div>, oppure -1 se non bilanciato.
 */
function trovaFineDivCorrispondente(html, divStart) {
  const firstTagEnd = html.indexOf(">", divStart);
  if (firstTagEnd === -1) return -1;

  let profondita = 1;
  let pos = firstTagEnd + 1;

  while (pos < html.length && profondita > 0) {
    const nextOpen = html.indexOf("<div", pos);
    const nextClose = html.indexOf("</div>", pos);

    if (nextClose === -1) return -1;

    if (nextOpen !== -1 && nextOpen < nextClose) {
      if (isAperturaDivValida(html, nextOpen)) {
        profondita++;
      }
      pos = nextOpen + 4;
    } else {
      profondita--;
      if (profondita === 0) {
        return nextClose + "</div>".length;
      }
      pos = nextClose + "</div>".length;
    }
  }

  return -1;
}

/**
 * Controlla se all'interno di una porzione HTML compare un altro <div con classe targetClass.
 * @param {string} contenutoInterno - Porzione interna di un div.tagged.
 * @param {string} targetClass - Classe da non trovare annidata (es. "tagged").
 * @return {boolean} True se è presente un div annidato con targetClass.
 */
function contieneDivConClasse(contenutoInterno, targetClass) {
  let pos = 0;

  while (pos < contenutoInterno.length) {
    const idx = contenutoInterno.indexOf("<div", pos);
    if (idx === -1) break;

    if (!isAperturaDivValida(contenutoInterno, idx)) {
      pos = idx + 4;
      continue;
    }

    const endTag = contenutoInterno.indexOf(">", idx);
    if (endTag === -1) break;

    const openTag = contenutoInterno.slice(idx, endTag + 1);
    const classAttr = estraiClasseDaOpenTag(openTag);
    if (haClasseEsatta(classAttr, targetClass)) {
      return true;
    }

    pos = endTag + 1;
  }

  return false;
}

/**
 * Elabora e valida un singolo blocco <div ... class="... tagged ...">...</div>.
 * @param {string} bloccoDiv - Blocco completo dal <div di apertura alla chiusura </div>.
 * @param {Object<string, *>} dati - Mappa chiave-valore dei dati normalizzati.
 * @param {string} [prefix=TAG_PREFIX] - Prefisso identificativo dei tag.
 * @param {string} [taggedClass=TAGGED_CLASS] - Classe che identifica i div condizionali.
 * @return {string} Blocco con tag sostituito oppure stringa vuota se non valorizzato.
 */
function elaboraDivTagged(bloccoDiv, dati, prefix = TAG_PREFIX, taggedClass = TAGGED_CLASS) {
  const firstCloseBracket = bloccoDiv.indexOf(">");
  const lastCloseTag = bloccoDiv.lastIndexOf("</div>");
  if (firstCloseBracket === -1 || lastCloseTag === -1 || lastCloseTag <= firstCloseBracket) {
    throw new Error(`Struttura div.${taggedClass} non valida o non chiusa correttamente.`);
  }

  // 1. Verifica che non vi siano div annidati con la stessa classe tagged
  const contenutoInterno = bloccoDiv.slice(firstCloseBracket + 1, lastCloseTag);
  if (contieneDivConClasse(contenutoInterno, taggedClass)) {
    throw new Error(
      `Violazione del requisito: un div.${taggedClass} non può contenere altri div.${taggedClass} annidati.`
    );
  }

  // 2. Verifica che il div.tagged contenga esattamente un tag TAG_<chiave>
  const tagTrovati = estraiTagInPorzione(contenutoInterno, prefix);
  if (tagTrovati.length !== 1) {
    throw new Error(
      `Violazione del requisito: un div.${taggedClass} deve contenere esattamente 1 tag ${prefix}..., trovati: ${tagTrovati.length}.`
    );
  }

  // 3. Decide se mantenere il div valorizzato o rimuoverlo completamente
  const unicoTag = tagTrovati[0];
  const valore = costruisciValoreChiave(dati, unicoTag.chiave);

  if (valore === "") {
    return "";
  }

  return rimpiazzaTutti(bloccoDiv, unicoTag.token, valore);
}

/**
 * Sostituisce i tag rimasti fuori dai div.tagged e ripulisce quelli non valorizzati.
 * @param {string} html - HTML già processato sui div.tagged.
 * @param {Object<string, *>} dati - Mappa chiave-valore dei dati normalizzati.
 * @param {string} [prefix=TAG_PREFIX] - Prefisso identificativo dei tag.
 * @return {string} HTML con tag esterni sostituiti o rimossi.
 */
function risolveTagEsterni(html, dati, prefix = TAG_PREFIX) {
  let output = html;

  for (const chiave in dati) {
    if (!Object.prototype.hasOwnProperty.call(dati, chiave)) continue;
    const valore = costruisciValoreChiave(dati, chiave);
    if (valore !== "") {
      output = rimpiazzaTutti(output, prefix + chiave, valore);
    }
  }

  // Rimuove eventuali tag TAG_<chiave> ancora presenti (non valorizzati o assenti in dati)
  const residui = estraiTagInPorzione(output, prefix);
  for (let i = residui.length - 1; i >= 0; i--) {
    const t = residui[i];
    output = output.slice(0, t.start) + output.slice(t.end);
  }

  return output;
}

/**
 * Sostituisce i tag nel template HTML. Nel template sono presenti tag nella
 * forma TAG_nome dove nome è l'intestazione di una colonna, normalizzata, e
 * vengono sostituiti dal valore corrispondente nella riga dell'attività.
 * Nel template i tag sono contenuti in <DIV> con classe "tagged" che vengono
 * eliminati se il valore associato al tag è vuoto.
 *
 * @param {Object<string, *>} dati - Dati normalizzati del record.
 * @param {string} template - Contenuto HTML del template.
 * @param {string} [prefix=TAG_PREFIX] - Prefisso dei tag nel template.
 * @param {string} [taggedClass=TAGGED_CLASS] - Classe che identifica i div condizionali.
 * @return {string} HTML compilato pronto per l'uso.
 */
function sostituzioneTag(dati, template, prefix = TAG_PREFIX, taggedClass = TAGGED_CLASS) {
  console.log("      Sostituzione dei valori ai tag nel template");
  let risultato = "";
  let pos = 0;

  // 1. Scansiona il template cercando i div con classe "tagged"
  while (pos < template.length) {
    const divStart = template.indexOf("<div", pos);
    if (divStart === -1) {
      risultato += template.slice(pos);
      break;
    }

    if (!isAperturaDivValida(template, divStart)) {
      risultato += template.slice(pos, divStart + 4);
      pos = divStart + 4;
      continue;
    }

    const openTagEnd = template.indexOf(">", divStart);
    if (openTagEnd === -1) {
      throw new Error("Tag <div non chiuso con '>' nel template.");
    }

    const openTag = template.slice(divStart, openTagEnd + 1);
    const classAttr = estraiClasseDaOpenTag(openTag);

    if (!haClasseEsatta(classAttr, taggedClass)) {
      // Div normale non tagged: copiamo solo il tag di apertura e proseguiamo all'interno
      risultato += template.slice(pos, openTagEnd + 1);
      pos = openTagEnd + 1;
      continue;
    }

    // 2. Trova la fine del div.tagged e lo valida/elabora per intero
    const divEnd = trovaFineDivCorrispondente(template, divStart);
    if (divEnd === -1) {
      throw new Error(`Chiusura </div> mancante per un div.${taggedClass}.`);
    }

    risultato += template.slice(pos, divStart);
    const bloccoDiv = template.slice(divStart, divEnd);
    risultato += elaboraDivTagged(bloccoDiv, dati, prefix, taggedClass);
    pos = divEnd;
  }

  // 3. Risolve o ripulisce eventuali tag presenti fuori dai div.tagged
  return risolveTagEsterni(risultato, dati, prefix);
}


/**
 * Determina se la descrizione attuale è assente o al di sotto della soglia minima.
 * @param {*} valoreDescrizione - Valore corrente di dati.descrizione.
 * @param {number} [sogliaMinima=MIN_LUNGHEZZA_DESCRIZIONE] - Numero minimo di caratteri.
 * @return {boolean} True se occorre generare/espandere la descrizione con l'IA.
 */
function descrizioneTroppoBreve(valoreDescrizione, sogliaMinima = CONFIG.MIN_LUNGHEZZA_DESCRIZIONE) {
  if (valoreDescrizione === undefined || valoreDescrizione === null) return true;
  const testoPulito = String(valoreDescrizione).replace(/\s+/g, " ").trim();
  return testoPulito.length < sogliaMinima;
}

/**
 * Costruisce l'endpoint REST di Gemini a partire dal modello configurato.
 * @return {string} URL completo per generateContent.
 */
function ottieniUrlGemini() {
  return `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.GEMINI_MODEL}:generateContent`;
}

/**
 * Costruisce il prompt testuale per generare o rifinire la descrizione dell'attività.
 * @param {Object<string, *>} dati - Dizionario normalizzato dei dati della locandina.
 * @return {string} Prompt completo da inviare al modello.
 */
function costruisciPromptDescrizione(dati) {
  const descrizioneAttuale = dati.descrizione ? String(dati.descrizione).trim() : "";

  const istruzioni = [
    "Sei un redattore che prepara il testo per la locandina di un'attività escursionistica o alpinistica (SAT).",
    "Scrivi in italiano un testo chiaro, coinvolgente e sintetico per la sezione 'Presentazione dell'attività'.",
    "Vincoli obbligatori:",
    "- Non inventare dati, orari, quote, difficoltà o informazioni assenti nei dati forniti.",
    "- Non includere la sequenza di caratteri 'TAG_'.",
    "- Non usare formattazione Markdown (niente asterischi, cancelletti o elenchi con trattini).",
    "- Restituisci solo il testo finale, senza titoli né commenti introduttivi."
  ];

  if (descrizioneAttuale) {
    istruzioni.push(
      "- Riscrivi e rendi più scorrevole la descrizione esistente mantenendo intatti tutti i fatti e i dettagli tecnici."
    );
  } else {
    istruzioni.push(
      "- Poiché manca una descrizione di base, componi una breve presentazione usando solo i campi disponibili."
    );
  }

  return (
    istruzioni.join("\n") +
    "\n\nDati attività (JSON):\n" +
    JSON.stringify(dati, null, 2)
  );
}

/**
 * Integra il testo generato da Gemini solo quando dati.descrizione è assente o troppo breve.
 * @param {Object<string, *>} dati - Dizionario completo dei dati della locandina (modificato in place).
 * @return {Object<string, *>} Dizionario dati aggiornato.
 */
function applicaGenerazioneIaADati(dati) {
  if (!descrizioneTroppoBreve(dati.descrizione, CONFIG.MIN_LUNGHEZZA_DESCRIZIONE)) {
    return dati;
  }

  const keyName = CONFIG.GEMINI_API_KEY_PROPERTY || "GEMINI_API_KEY";
  const apiKey = PropertiesService.getScriptProperties().getProperty(keyName);
  if (!apiKey) {
    throw new Error(`${keyName} non trovata in Proprietà script.`);
  }

  const prompt = costruisciPromptDescrizione(dati);

  const payload = {
    contents: [
      {
        role: "user",
        parts: [{ text: prompt }]
      }
    ],
    generationConfig: {
      temperature: CONFIG.GEMINI_TEMPERATURE
    }
  };

  const response = UrlFetchApp.fetch(ottieniUrlGemini(), {
    method: "post",
    contentType: "application/json",
    headers: {
      "x-goog-api-key": apiKey
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText("UTF-8");

  if (statusCode < 200 || statusCode >= 300) {
    console.warn(`Generazione IA non riuscita (HTTP ${statusCode}): ${responseText}`);
    return dati;
  }

  const testoGenerato = estraiTestoDaRispostaGemini(responseText);
  if (testoGenerato) {
    dati.descrizione = testoGenerato;
  }

  return dati;
}

/**
 * Estrae in modo sicuro il testo generato dalla risposta JSON di Gemini.
 * @param {string} responseBody - Corpo JSON restituito da UrlFetchApp.
 * @return {string} Testo estratto e ripulito, oppure stringa vuota.
 */
function estraiTestoDaRispostaGemini(responseBody) {
  const parsed = JSON.parse(responseBody);
  const candidate = parsed && parsed.candidates && parsed.candidates[0];
  const parts = candidate && candidate.content && candidate.content.parts;

  if (!Array.isArray(parts)) return "";

  const testi = [];
  for (let i = 0; i < parts.length; i++) {
    if (parts[i] && typeof parts[i].text === "string") {
      testi.push(parts[i].text);
    }
  }

  return testi.join("\n").trim();
}