function cancellaEventiCalendarioPrincipale() {
  const DRY_RUN = false; // Metti false SOLO quando sei sicuro di voler eliminare davvero

  // Imposta l'intervallo di date (es. dal 1° gennaio 2026 al 31 dicembre 2026)
  const dataInizio = new Date("2026-01-01T00:00:00");
  const dataFine   = new Date("2027-12-31T23:59:59");

  const cal = CalendarApp.getDefaultCalendar();
  const eventi = cal.getEvents(dataInizio, dataFine);

  Logger.log(`Eventi trovati tra ${dataInizio.toISOString()} e ${dataFine.toISOString()}: ${eventi.length}`);

  let eliminati = 0;

  // Scorre all'indietro per evitare problemi con raccolte/indici durante la rimozione
  for (let i = eventi.length - 1; i >= 0; i--) {
    const ev = eventi[i];
    const titolo = ev.getTitle();
    const inizio = ev.getStartTime();

    if (DRY_RUN) {
      Logger.log(`[DRY RUN] Eliminerei: "${titolo}" (${inizio})`);
    } else {
      ev.deleteEvent();
      eliminati++;
      Logger.log(`Eliminato: "${titolo}" (${inizio})`);
    }
  }

  Logger.log(DRY_RUN
    ? `Prova completata: ${eventi.length} eventi individuati (nessuno eliminato).`
    : `Operazione completata: ${eliminati} eventi eliminati.`);
}

function formattaData(data) {
  if (data instanceof Date) {
    var giorno = data.getDate();
    var mesi = [
      "gennaio", "febbraio", "marzo", "aprile",
      "maggio", "giugno", "luglio", "agosto",
      "settembre", "ottobre", "novembre", "dicembre"
    ];
    var mese = mesi[data.getMonth()];
    var anno = data.getFullYear();
    return giorno + " " + mese + " " + anno;
  } else {
    Logger.log("    Il valore non è un oggetto Date nativo: " + data);
    throw new Error("    Il valore non è un oggetto Date nativo: " + data)
  }
}

function formattaDataOra(ora) {
  if (ora instanceof Date) {
    var giorno = ("0" + ora.getDate()).slice(-2);
    var mese = ("0" + (ora.getMonth() + 1)).slice(-2);
    var anno = ora.getFullYear();
    var ore = ("0" + ora.getHours()).slice(-2);
    var minuti = ("0" + ora.getMinutes()).slice(-2);
    return giorno + "/" + mese + "/" + anno + " alle " + ore + ":" + minuti;
  } else {
    Logger.log("    Il campo 'data' o 'data2' non è un oggetto Date nativo: " + data);
    throw new Error("    Il campo 'data' o 'data2' non è un oggetto Date nativo: " + data)
  }
}

