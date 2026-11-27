function onOpen(e) {
  SpreadsheetApp.getUi()
    .createMenu("🏔️ Gestione Escursioni")
    .addItem("Ricalcolo soft", "ricalcoloSoft")
    .addItem("Scansione completa", "sincronizza")
    .addToUi();
}

function getRigheSelezionate(sheet, rigaIntestazione) {
  const rangeList = sheet.getActiveRangeList();
  if (!rangeList) return [];

  const righe = new Set();

  rangeList.getRanges().forEach((range) => {
    const startRow = range.getRow();
    const endRow = range.getLastRow();

    for (let r = startRow; r <= endRow; r++) {
      if (r > rigaIntestazione) righe.add(r);
    }
  });

  return [...righe].sort((a, b) => a - b);
}

/**
 * Questa funzione ha lo stesso effetto di "sporcare" il digest per
 * indurre un ricalcolo anaolgo a quell che si avrebbe modificando i
 * dati nello spreadsheet master. Solo la locandina viene effettivamente
 * ricreata, mentre il modulo di iscrizione, e il calendario vengono
 * aggiornati, il foglio degli iscritti ed il modulo di aggiornamento
 * restano intatti, e gli aggiornamenti non vengono modificati.
 * Equivale a cancellare il digest nel foglio parametri, ma viene
 * qui realizzanto invalidando il digest del master memorizzato
 * nell'array scaricato al momento della creazione del contesto.
 * ATTENZIONE: non rimovuovere i link delle risorse nel foglio parametri
 * per ottenerne la ricreazione. I vecchi file non vengono rimossi, e
 * quindi si producono file con lo stesso nome e contenuto potenzialmente
 * diverso: non farlo!
 */
function ricalcoloSoft() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const indiciRighe = getRigheSelezionate(sheet, 1);
  if (indiciRighe.length !== 1) {
    ui.alert("Attenzione, seleziona una sola riga", ui.ButtonSet.OK);
    return;
  }

  const i = indiciRighe[0] - 1; // Converte in indice di array
  const ctx = generaContesto();
  ctx.parameterRow = {
    "content": getRowAsDictionaryFast(ctx.datiParametri, ctx.coordAttivitaParametri, i),
    "index": i
  }

  const colonnaDigest = Object.keys(ctx.parameterRow.content).indexOf(normalizzaStringa(CONFIG.COL_DIGEST))
  const nomeAttivita = ctx.datiParametri[i][ctx.coordAttivitaParametri.colonna];
  const digest = sheet.getRange(i + 1, colonnaDigest + 1).getValue().slice(0,4);
  const colonnaAttivitaMaster = ctx.datiMaster.map(riga => riga[ctx.coordAttivitaMaster.colonna]);
  const indiceRigaMaster = colonnaAttivitaMaster.indexOf(nomeAttivita);
  const risposta = ui.alert(
    "Conferma operazione",
    `Vuoi davvero fare un ricalcolo soft della riga ${indiciRighe[0]} (${nomeAttivita}, ${digest}...)?`,
    ui.ButtonSet.YES_NO
  );
  if (risposta !== ui.Button.YES) {
    return;
  }
  // Invalido il digest
  // sheet.getRange(i + 1, colonnaDigest + 1).setValue("xxxx");
  ctx.datiParametri[i][colonnaDigest] = "xxxx";
  sincronizzaAttivita(indiceRigaMaster, ctx);

  // Esempio: rimozione della riga se confermata
  //sheet.deleteRow(numRiga);
}