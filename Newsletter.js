const CHIAVI_ESCLUSE_AI = new Set([
  "prova_gita",
  "link",
  "note"
]);

/**
 * Estrae dal dizionario completo della riga solo le coppie Intestazione -> Valore
 * non vuote e rilevanti per la newsletter.
 */
function getMasterRowAsDictionaryClean(ctx, k) {
  const dict = getRowAsDictionaryFast(ctx.datiMaster, ctx.coordAttivitaMaster, k);
  const cleanDict = {};
  Object.entries(dict).forEach(([key, val]) => {
    if (!key || CHIAVI_ESCLUSE_AI.has(key)) {
      return;
    }
    if (val === null || val === undefined || (typeof val === "string" && val.trim() === "")) {
      return;
    }
    cleanDict[key] = (val instanceof Date && !Number.isNaN(val.getTime()))
      ? Utilities.formatDate(val, Session.getScriptTimeZone(), "dd/MM/yyyy")
      : val;
  })
  return cleanDict;
}

function promptGemini(prompt, maxOutputTokens) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(CONFIG.GEMINI_API_KEY_PROPERTY);
  if (!apiKey || !apiKey.trim()) {
    throw new Error(`Proprietà mancante: impostare "${CONFIG.GEMINI_API_KEY_PROPERTY}" nelle proprietà dello script.`);
  }
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.GEMINI_MODEL}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        temperature: CONFIG.GEMINI_TEMPERATURE,
        maxOutputTokens: maxOutputTokens
      }
    })
  });

  const code = response.getResponseCode();
  const body = JSON.parse(response.getContentText());

  if (code !== 200) {
    throw new Error(`Errore Gemini API (${code}): ${body?.error?.message || response.getContentText()}`);
  }

  const candidate = body?.candidates?.[0];
  const finishReason = candidate?.finishReason;
  const usage = body?.usageMetadata;

  const parts = candidate?.content?.parts || [];
  const textPart = parts.find(p => !p.thought && typeof p.text === "string") || parts[0];
  let testo = textPart?.text?.trim();

  if (!testo) {
    throw new Error(`Risposta vuota da Gemini.`);
  }

  // Eventuale pulizia dei delimitatori markdown ```html ... ``` se il modello li include
  testo = testo.replace(/^```html\s*/i, "").replace(/```$/i, "").trim();

  if (finishReason === "MAX_TOKENS") {
    const nomeAttivita = dict["Nome attività"] || "senza nome";
    const infoToken = `maxOutputTokens=${CONFIG.GEMINI_MAX_OUTPUT_TOKENS}, output=${usage?.candidatesTokenCount ?? "?"}, thinking=${usage?.thoughtsTokenCount ?? "?"}`;

    console.warn(`⚠️ [MAX_TOKENS] Output troncato per "${nomeAttivita}" (${infoToken})`);

    const bannerWarning = `
<div style="margin: 15px 10px 5px 10px; padding: 12px 15px; background-color: #fef2f2; border: 2px solid #dc2626; border-left: 6px solid #dc2626; color: #991b1b; font-family: Arial, sans-serif; font-size: 13px;">
  <strong>⚠️ ATTENZIONE – TESTO POTENZIALMENTE TRONCATO (MAX_TOKENS)</strong><br>
  La generazione per <em>"${nomeAttivita}"</em> ha raggiunto il limite massimo di token (${infoToken}). Verificare la completezza del blocco sottostante o aumentare <code>maxOutputTokens</code>.
</div>`;

    return `${bannerWarning}\n${testo}`;
  }
  return testo;
}

function generaSezioneNewsletter(dict) {
  /*
  const istruzioniCorpo = `
Sei il redattore della newsletter della SAT di Trento.
Ricevi un oggetto JSON con i dati di un'attività in programma.
Scrivi una presentazione dell'attività in HTML, composta da:
- una riga per la data, considerando che due date separate da un trattino indicano un periodo da-a. Le date vanno indicate con giorno, mese alfanumerico ed anno, senza riemimento a sinistra con 0. I periodi vanno indicati con "Da(l)", "A(l)" con le date indicate come sopra. La riga va formattata in corpo 11, colore #1e293b, maiuscolo e grassetto
- una riga di intestazione con il titolo della gita in corpo 17, maiuscolo, grassetto, e colore #005596, seguita dal contenuto del campo "Tipo di attività" corpo 15, grigio scuro, corsivo, racchiuso tra parentesi
- un paragrafo breve, chiaro e invogliante (3-5 righe) in italiano naturale, integrando in modo fluido luogo, tipologia, descrizione e dati tecnici presenti (dislivello, lunghezza, durata, quota, partenza, autobus).
- sulla sinistra colloca una barra verticaledi colore blu
- racchiudi il testo in un box di colore grigio, con un margine di 10px
Regole ferree:
- Usa SOLO i dati presenti nel JSON; non inventare orari, quote o dettagli assenti.
- Se un dato manca (es. niente dislivello per una serata culturale), ignorarlo senza segnalarne la mancanza.
- Non ripetere data e titolo nell'apertura, oppure integrali in modo scorrevole.
- Inserisci un separatore nero sopra il box, ad una distanza di 20px
- Restituisci esclusivamente il codice HTML richiesto, senza alcun testo introduttivo, commento o frase di accompagnamento prima o dopo.
`; */
  const promptCorpo = `
Sei il redattore della newsletter della SAT di Trento.
Ricevi un oggetto JSON con i dati di un'attività in programma.
Scrivi una presentazione dell'attività in HTML, che segue questo schema HTML:
<hr class="separatore">
<div class="scheda-attivita">
  <div class="riga-data">...</div>
  <div class="riga-titolo">
    <span class="titolo-gita">...</span> <span class="tipo-attivita">(...)</span>
  </div>
  <p class="testo-attivita">...</p>
</div>
Regole sulle classi e sui contenuti:
- In ".riga-data" inserisci la data o il periodo (due date separate da trattino indicano un periodo: usa "Da(l) ... a(l) ..."; giorno senza zero iniziale, mese alfanumerico e anno).
- In ".riga-titolo" metti il titolo dell'attività dentro <span class="titolo-gita">...</span> e, subito dopo uno spazio, il contenuto di "Tipo di attività" tra parentesi dentro <span class="tipo-attivita">(...)</span>.
- In ".testo-attivita" scrivi un paragrafo breve, chiaro e invogliante (3-5 righe) in italiano naturale.
Sulla sinistra colloca una barra verticale di colore blu
Racchiudi il testo in un box di colore grigio, con un margine di 10px
Regole ferree:
- Usa SOLO i dati presenti nel JSON; non inventare orari, quote o dettagli assenti.
- Se un dato manca (es. niente dislivello per una serata culturale), ignorarlo senza segnalarne la mancanza.
- Non ripetere data e titolo nell'apertura, oppure integrali in modo scorrevole
- NON aggiungere attributi style="" inline
- Restituisci esclusivamente il codice HTML richiesto, senza alcun testo introduttivo, commento o frase di accompagnamento prima o dopo.
`;
  console.log("Generazione sezione")
  const prompt = [
    promptCorpo,
    "",
    "Dati attività (JSON):",
    JSON.stringify(dict, null, 2)
  ].join("\n");

  return promptGemini(prompt, 2048);
}

/**
 * Genera il corpo HTML della newsletter a partire da un array di indici del foglio Master.
 * @param {Object} ctx - Contesto condiviso dello script.
 * @param {Array<number>} lista - Array di indici di attività.
 * @return {string} Frammento HTML completo del corpo (senza testa e coda).
 */
function assemblaAttivita(ctx, lista) {
  if (!Array.isArray(lista)) {
    throw new Error("assemblaCorpoNewsletter: il parametro 'attivitaList' deve essere un array.");
  }

  if (lista.length === 0) {
    return "<p>Nessuna attività in programma per questo periodo.</p>";
  }

  const frammentiHtml = lista.map((indice, pos) => {
    const dict = getMasterRowAsDictionaryClean(ctx, indice);
    if (!dict || typeof dict !== "object") {
      throw new Error(
        `assemblaCorpoNewsletter: dizionario non valido per l'indice ${indice} (posizione ${pos}).`
      );
    }
    return generaSezioneNewsletter(dict);
  });

  return frammentiHtml.join("\n\n");
}

/**
 * Carica il template HTML dal progetto Apps Script e sostituisce `TAG_attivita`
 * con il blocco HTML delle attività generato per gli indici indicati.
 *
 * @param {Object} ctx - Contesto condiviso dello script.
 * @param {Array<number>} attivitaList - Array di indici di attività.
 * @return {string} HTML completo con le attività integrate.
 */
function costruisciNewsletter(ctx, data, attivitaList) {
  const templateHtml = HtmlService.createHtmlOutputFromFile(CONFIG.NEWSLETTER_TEMPLATE_NAME).getContent();
  const promptIntroduzione = `
  Sei il redattore delle newsletter della SAT di trento.
  Ricevi un testo html contenente le descrizione delle attività del mese di ${data.mese}.
  A partire da questo devi scrivere una breve introduzione, 50 parole circa, salutando i soci e facendo un sommario delle attività.
  Il testo deve essere fluente, piacevole e non tecnico.
  Il testo deve essere pronto per essere incorporato come testo in un paragrafo HTML.
  Il testo non deve contenere alcuna formattazione.
  Restituisci esclusivamente il codice HTML richiesto, senza alcun testo introduttivo, commento o frase di accompagnamento prima o dopo.
  Nel saluto ai soci sono concesse argomentazioni sulla stagione, e altro attinente alla cultura alpina del Trentino.
  Nella descrizione dell'attività attieniti strettamente ai contenuti dell'HTML seguenete:
  `;

  const intestazioneHtml = `
  <header class="intestazione-newsletter">
  <p class="nl-occhiello">NEWSLETTER SOCI · GENNAIO 2027</p>
  <h1 class="nl-titolo">Programma di gennaio</h1>
  <p class="nl-sottotitolo">Attività sociali e serate culturali</p>
  </header>
  `;
  const corpoHtml = assemblaAttivita(ctx, attivitaList);

  const prompt = [
    promptIntroduzione,
    "\n",
    corpoHtml
  ].join("\n");
  const introduzioneHtml = promptGemini(prompt, 8192);

  return templateHtml
    .replaceAll("TAG_intestazione", () => intestazioneHtml)
    .replaceAll("TAG_introduzione", () => introduzioneHtml)
    .replaceAll("TAG_attivita", () => corpoHtml);
}

function generaPdfNewsletter(htmlCompleto, nomeFilePdf, folderId) {
  const htmlBlob = Utilities.newBlob(htmlCompleto, MimeType.HTML, "newsletter.html");
  const pdfBlob = htmlBlob.getAs(MimeType.PDF).setName(nomeFilePdf);

  const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
  return folder.createFile(pdfBlob);
}

function testNewsletter() {
  const ctx = generaContesto();
  //const dict = getMasterRowAsDictionaryClean(ctx, 169);
  //const voce = generaSEzioneNewsletter(dict);
  const newsletter = costruisciNewsletter(ctx, { mese: "gennaio", anno: "2026" }, [169, 7, 9]);

  generaPdfNewsletter(newsletter, "provaNewsletter", "1A14UUu5nQWPic22jdFz1UykSrjMh4Pei")

  const draft = GmailApp.createDraft("", "Prova html", "plainTextFallback", { htmlBody: newsletter });
  console.log("Anteprima inviata");
  return draft;
}

