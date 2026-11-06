/**
 * Trigger installato sul foglio: scatta appena un proponente invia un aggiornamento tramite il form.
 */
function onAggiornamentoFormSubmit(e) {
  if (!e || !e.namedValues) {
    Logger.log("⚠️ L'evento di form submit non contiene dati validi.");
    return;
  }

  var valori = e.namedValues;

  // Campi fissi ed esatti del form di aggiornamento
  var campoNomeAttivita = "Nome attività";
  var campoAggiornamento = "Aggiornamento";

  if (!valori[campoNomeAttivita] || !valori[campoAggiornamento]) {
    throw new Error("GRAVE PROBLEMA: Nel modulo di aggiornamento mancano i campi obbligatori '" + campoNomeAttivita + "' o '" + campoAggiornamento + "'.");
  }

  var nomeAttivita = String(valori[campoNomeAttivita][0]).trim();
  var testoAggiornamento = String(valori[campoAggiornamento][0]).trim();

  Logger.log("🚀 Ricevuto aggiornamento immediato per l'attività: " + nomeAttivita);

  // 1. Trova la riga nel foglio "Parametri" (ora nello stesso file!)
  var localRowIndex = getOrCreateLocalRow(nomeAttivita, false);
  if (!localRowIndex) {
    Logger.log("❌ Impossibile trovare la riga nei Parametri per l'attività: " + nomeAttivita);
    return;
  }

  // 2. Invalida il digest nel foglio Parametri per forzare la sincronizzazione asincrona della locandina
  invalidaDigest(nomeAttivita, localRowIndex);

  // 3. Invia IMMEDIATAMENTE la mail di notifica a tutti gli iscritti
  inviaNotificaImmediataAiscritti(localRowIndex, testoAggiornamento, nomeAttivita);
}

/**
 * Invalida il digest azzerando la cella corrispondente nel foglio Parametri.
 */
function invalidaDigest(nomeAttivita, localRowIndex) {
  var colDigestName = CONFIG.COL_DIGEST || "Digest";
  setParameterByName(localRowIndex, colDigestName, "");
  Logger.log("🔄 Digest invalidato per l'attività: " + nomeAttivita);
}

/**
 * Invia subito la notifica agli iscritti leggendo dal modulo di iscrizione dell'attività.
 */
function inviaNotificaImmediataAiscritti(localRowIndex, testoAggiornamento, nomeAttivita) {
  var urlIscrizione = getParameterByName(localRowIndex, CONFIG.COL_ISCRIZIONE);
  if (!urlIscrizione) {
    Logger.log("⚠️ Nessun modulo di iscrizione trovato per l'attività: " + nomeAttivita);
    return;
  }

  var formId = estraiIdFormDaUrl(urlIscrizione);
  if (!formId) return;

  var form = FormApp.openById(formId);
  var destinationId = form.getDestinationId();
  if (!destinationId) {
    Logger.log("ℹ️ Nessun foglio di risposta collegato al modulo di iscrizione.");
    return;
  }

  var spreadsheetRisposte = SpreadsheetApp.openById(destinationId);
  var sheetRisposte = spreadsheetRisposte.getSheets()[0];
  var datiRisposte = sheetRisposte.getDataRange().getValues();

  if (datiRisposte.length <= 1) {
    Logger.log("ℹ️ Nessun iscritto presente al momento.");
    return;
  }

  // Controllo rigoroso della colonna "Indirizzo email"
  var intestazioni = datiRisposte[0];
  var colEmailIdx = -1;
  for (var c = 0; c < intestazioni.length; c++) {
    if (String(intestazioni[c]).trim() === "Indirizzo email") {
      colEmailIdx = c;
      break;
    }
  }

  if (colEmailIdx === -1) {
    throw new Error("GRAVE PROBLEMA: La colonna 'Indirizzo email' non è presente nel foglio delle risposte del modulo di iscrizione.");
  }

  // Estrazione email uniche
  var emailSet = {};
  for (var r = 1; r < datiRisposte.length; r++) {
    var email = String(datiRisposte[r][colEmailIdx]).trim();
    if (email && email.indexOf("@") > -1) {
      emailSet[email] = true;
    }
  }
  var listaEmail = Object.keys(emailSet);

  if (listaEmail.length === 0) {
    Logger.log("ℹ️ Nessun indirizzo email valido tra gli iscritti.");
    return;
  }

  var oggetto = "Aggiornamento urgente - Escursione: " + nomeAttivita;
  var corpoMessaggio = "Ciao!\n\n" +
    "Ti segnaliamo un aggiornamento importante inviato dall'organizzatore per l'attività:\n" +
    "📌 " + nomeAttivita + "\n\n" +
    "Dettagli della modifica:\n" +
    "----------------------------------------\n" +
    testoAggiornamento + "\n" +
    "----------------------------------------\n\n" +
    "Cordiali saluti,\nL'organizzazione";

  /**
   * try {
   *   GmailApp.sendEmail(Session.getActiveUser().getEmail(), oggetto, corpoMessaggio, {
   *     bcc: listaEmail.join(","),
   *     name: "Segreteria Escursioni"
   *   });
   *  Logger.log("✅ Notifica immediata inviata con successo a " + listaEmail.length + " iscritti.");
   * } catch (err) {
   * Logger.log("❌ Errore durante l'invio della mail: " + err.message);
   * }
  */
}

function estraiIdFormDaUrl(url) {
  var match = url.match(/\/d\/([a-zA-Z0-9-_]+)/);
  return match ? match[1] : null;
}

function testOnAggiornamentoFormSubmit() {
  // 1. Creiamo un oggetto evento "finto" che replica esattamente la struttura di un FormSubmit
  var mockEvent = {
    namedValues: {
      "Informazioni cronologiche": [new Date().toLocaleString()],
      "Indirizzo email": ["tuamail@test.com"],
      // IMPORTANTE: Metti qui il nome esatto di un'attività realmente esistente nel tuo foglio Parametri
      "Nome attività": ["30° raduno sci alpinistico ai Piedi del Vioz"], 
      "Aggiornamento": ["Test di prova: la partenza è anticipata alle ore 7:00 a causa delle previsioni meteo."]
    }
  };

  Logger.log("🧪 Avvio test manuale di onAggiornamentoFormSubmit...");

  // 2. Chiamiamo la funzione reale passandole l'evento finto
  onAggiornamentoFormSubmit(mockEvent);
  
  Logger.log("🏁 Test completato.");
}
