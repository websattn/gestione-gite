/**
 * Trigger installato sul foglio: scatta appena un proponente invia un aggiornamento tramite il form.
 */
function onAggiornamentoFormSubmit(e) {
  if (!e || !e.namedValues) {
    Logger.log("⚠️ L'evento di form submit non contiene dati validi.");
    return;
  }
  // Estrazione dei campi nel modulo consegnato
  var valori = e.namedValues;
  try {
    var nomeAttivita = String(valori[CONFIG.COL_NOME_ATTIVITA][0]);
    var testoAggiornamento = String(valori[CONFIG.COL_TESTO_AGGIORNAMENTO][0]);
    // intercetta campi vuoti, anche se impossibile se il modulo è ben fatto
    if (!nomeAttivita || !nomeAttivita[0] || !testoAggiornamento || !testoAggiornamento[0]) {
      throw new Error("Dati mancanti");
    }
  } catch (e) {
    // Fallisce solo se il modulo è fatto male
    throw new Error("❌ Errore critico: l'evento non contiene le informazioni attese");
  }
  Logger.log("🚀 Ricevuto aggiornamento per l'attività: " + nomeAttivita);
  Logger.log("   Ricostruisco la lista dei partecipanti");
  // Recupera i dati nelo sheet dei parametri
  const sheetParametri = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_PARAMETRI);
  const datiParametri = sheetParametri.getDataRange().getValues();
  // Calcola le coordinate dell'intestazione
  const coordAttivitaParametri = localizzaNomeAttivita(datiParametri);
  // Trova la riga corrispndente all'attività indicata nel modulo
  const indiceRigaParametri = datiParametri.findIndex(row => row[coordAttivitaParametri.colonna] === nomeAttivita);
  // Costruisce il dizionario intestazione -> riga dei parametri per l'attività indicata 
  const parameterRow = getRowAsDictionaryFast(datiParametri, coordAttivitaParametri, indiceRigaParametri)
  // Recupera la URL del modulo di iscrizione dai parametri
  const urlIscrizione = parameterRow[normalizzaStringa(CONFIG.COL_ISCRIZIONE)];
  // Accede allo spreadsheet con le risposte dei partecipanti
  const idFormIscrizione = urlIscrizione.match(/\/d\/([a-zA-Z0-9-_]+)/)[1];
  const form = FormApp.openById(idFormIscrizione);
  const idFoglioIscritti = form.getDestinationId();
  // Accede al foglio con le risposte dei partecipanti
  const spreadsheetIscrizioni = SpreadsheetApp.openById(idFoglioIscritti);
  const foglioIscrizioni = spreadsheetIscrizioni.getSheets()[0];
  const datiIscrizioni = foglioIscrizioni.getDataRange().getValues();
  // Cerca la riga con gli header (dovrebbe essere la prima)
  let colonnaEmail = -1;
  const rigaEmail = datiIscrizioni.findIndex(row => {
    colonnaEmail = row.findIndex(cell => normalizzaStringa(cell) === normalizzaStringa(CONFIG.COL_EMAIL_PARTECIPANTE));
    return colonnaEmail !== -1; // Interrompe la ricerca appena trova la riga con la colonna valida
  });
  if (colonnaEmail === -1) {
    throw new Error(`❌ Errore critico: impossibile trovare la colonna "${CONFIG.COL_EMAIL_PARTECIPANTE}" nel foglio di lavoro.`);
  }
  // Estrae la colonna degli iscritti (senza ripetizioni) 
  const iscritti = [...new Set(datiIscrizioni.slice(rigaEmail + 1).map(row => row[colonnaEmail]))];
  Logger.log("  Ho generato l'elenco di " + iscritti.length + " indirizzi email");
  // Ripulisco da eventuali problemi e converto in stringa di nomi separati da ,
  const stringaIscritti = iscritti.filter(email => email && email.trim() !== "").join(",");

  // Costruisce il corpo del messaggio
  var oggetto = "Aggiornamento Escursione " + nomeAttivita;
  var corpoMessaggio = "Ciao!\n\n" +
    "Ti segnaliamo un aggiornamento all'attività a cui sei iscritto:\n" +
    "📌 " + nomeAttivita + "\n\n" +
    "Dettagli della modifica:\n" +
    "----------------------------------------\n" +
    testoAggiornamento + "\n" +
    "----------------------------------------\n\n" +
    "Cordiali saluti \n SAT - sezione di Trento";
  Logger.log(corpoMessaggio);

  try {
    GmailApp.sendEmail(Session.getActiveUser().getEmail(), oggetto, corpoMessaggio, {
//      GmailApp.sendEmail("i.martignoni@gmail.com", oggetto, corpoMessaggio, {
      bcc: stringaIscritti,
      name: "Segreteria Escursioni"
    });
    Logger.log("✅ Notifica immediata inviata con successo a " + iscritti.length + " iscritti.");
  } catch (err) {
    throw new Error("❌ Errore durante l'invio della mail: " + err.message);
  }


  // Questo potrebbe non servire (c'è il conteggio degli aggiornamenti)
  // Bisogna creare l'ambiente locale per invalidare il digest, e poi scaricare la lista degli iscritti 
  // 2. Invalida il digest nel foglio Parametri per forzare la sincronizzazione asincrona della locandina
  //invalidaDigest(nomeAttivita, localRowIndex);
}

/**
 * Invalida il digest azzerando la cella corrispondente nel foglio Parametri.
 */
function invalidaDigest(nomeAttivita, localRowIndex) {
  var colDigestName = CONFIG.COL_DIGEST || "Digest";
  setParameterByName(localRowIndex, colDigestName, "");
  Logger.log("🔄 Digest invalidato per l'attività: " + nomeAttivita);
}



function testFormSubmitInDebug() {
  // Simula l'oggetto 'e' che Google invia quando un utente compila il Form
  const mockEvent = {
    // Le chiavi corrispondono alle esatte domande (titoli dei campi) del tuo Google Form
    namedValues: {
      "Informazioni cronologiche": ["11/06/2026 18:30:00"],
      "Indirizzo email": ["augusto.ciuffoletti@gmail.com"],
      "Nome attività": ["Malga Primaluna di Sopra"],
      "Aggiornamento": ["Invio di test"]
    },

    // (Facoltativo) Se nel codice usi e.range per leggere o scrivere sulla riga del foglio collegato
    range: SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getRange("A2:D2")
  };

  // Chiama la tua funzione reale passandole l'evento fittizio
  onAggiornamentoFormSubmit(mockEvent);
}
