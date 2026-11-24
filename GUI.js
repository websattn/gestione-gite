function onOpen(e) {
  SpreadsheetApp.getUi()
    .createMenu("🏔️ Gestione Escursioni")
    .addItem("Elabora righe selezionate", "elaboraRigheSelezionate")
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

function elaboraRigheSelezionate() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const indiciRighe = getRigheSelezionate(sheet, 1);

  if (indiciRighe.length === 0) {
    ui.alert("Attenzione", "Seleziona almeno una riga di dati.", ui.ButtonSet.OK);
    return;
  }

  // Esempio: [3, 5, 6]
  for (const numRiga of indiciRighe) {
    const etichetta = sheet.getRange(numRiga, 1).getDisplayValue() || `Riga ${numRiga}`;

    const risposta = ui.alert(
      "Conferma operazione",
      `Vuoi davvero procedere sulla riga ${numRiga} (${etichetta})?`,
      ui.ButtonSet.YES_NO
    );

    if (risposta !== ui.Button.YES) {
      console.log(`Riga ${numRiga} saltata dall'utente.`);
      continue;
    }

    // Esempio: rimozione della riga se confermata
    //sheet.deleteRow(numRiga);
  }
}