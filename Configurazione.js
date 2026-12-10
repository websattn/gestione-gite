// ==========================================
// CONFIGURAZIONE E COSTANTI GLOBALI
// ==========================================
// var MASTER_SPREADSHEET_ID = "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8";

var CONFIG = {
  // Nomi di fogli e colonne locali ("Parametri")
  SHEET_PARAMETRI: "Parametri",
  SHEET_AGGIORNAMENTI: "Aggiornamenti",
  COL_DATA: "Data",
  COL_DATA2: "Data2",
  COL_NOME_ATTIVITA: "Nome attività",
  COL_DIGEST: "Digest",
  COL_LOCANDINA: "Locandina",
  COL_ISCRIZIONE: "Iscrizione",
  COL_AGGIORNAMENTI: "Aggiornamenti",
  COL_CALENDARIO: "Calendario",
  /**
   * Questo è l'archivio singleton, solo una gita
   */
  // MASTER_SPREADSHEET_ID: "1LseSuwWdkHbpHN5Yldr9dCxYKaTHChr32byA8_3gMD0",
  /**
   * Questo è l'archivio fasullo, con i miei test
   */
  // MASTER_SPREADSHEET_ID: "1iI3Wg3YCWHluZci9vbT7mimoYdUZp0rIpS7-k2RafI8",
  /**
   * Questo è l'archivio vero, in sola lettura
   */
  MASTER_SPREADSHEET_ID: "1puJFf48GYcLA_m3367Op7O7nc6ya4AejCZ9d4M9viC8",
  // Nome del foglio nel Master
  MASTER_SHEET_NAME: "Gite",
  MASTER_MAX_PROLOGUE_LINES: 20,

  // Nomi di colonne nel Master
  COL_PROPONENTE: "Proposto da",
  COL_INFO_ISCRIZIONE: "Info iscrizione",
  COL_DESCRIZIONE: "Descrizione in breve",
  COL_LUOGO: "Catena/Luogo",
  
  // Nomi nel foglio delle iscrizioni
  COL_EMAIL_PARTECIPANTE: "Indirizzo email",

  // Nomi nel foglio degli aggiornamenti
  COL_TESTO_AGGIORNAMENTO: "Aggiornamento",

  // Costanti nella generazione della locandina
  TEMPLATE_HTML_NAME: "locandina",
  MIN_LUNGHEZZA_DESCRIZIONE: 120, //parole

  // Costanti nella generazione del template
  NEWSLETTER_TEMPLATE_NAME: "newsletter",

  // Nomi delle cartelle in Google Drive
  ROOT_FOLDER: "V_0.3",
  SUB_TEMPLATE: "Template",
  SUB_MODULI: "Moduli",
  SUB_LOCANDINE: "Locandine",
  FOLDER_PDF_ID: "1qPbGrP1tqsIGKt2zw2W9DDQ5cHFVRunp",
  
  // Nomi dei file di template
  //TEMPLATE_LOCANDINA: "locandina.html",
  //TEMPLATE_HTML_ID: "17v3nylyJcMwRVTLPB3Xh9Xu8kQnBUPkG",
  TEMPLATE_MODULO_ISCRIZIONE: "Iscrizioni",
  
  // Google Form Globale per gli Aggiornamenti
  BASE_FORM_AGGIORNAMENTI_URL: "https://docs.google.com/forms/d/e/1FAIpQLSeoa7w2ZTAnCOQRgHLPSatqPozoUva3nIGCiXhGHVU20bDoUg/viewform",
  ENTRY_ID_AGGIORNAMENTO: "entry.871749403",
  // ID dello Spreadsheet che raccoglie le risposte del form degli aggiornamenti
  // MASTER_RISPOSTE_AGG_ID: "1lil-m7ZfdL0gf3nVDBSAs9nSMafdfog4-xY9OhCqlnw",

  // Calendario
  //  CALENDAR_ID: "websattn@gmail.com",
  CALENDAR_ID: "198a9c3083030d30765b9f4df0b20348712c3d35511d31c079384a1d6f5e2cad@group.calendar.google.com",

  // Modulo di iscrizione
  TITOLO_NOTE: "Note",

  // Gemini
  // GEMINI_MODEL: "gemini-3.1-flash-lite",
   GEMINI_MODEL: "gemini-3.5-flash-lite",
  GEMINI_TEMPERATURE: 0.4,
  GEMINI_API_KEY_PROPERTY: "GEMINI_API_KEY",
  GEMINI_MAX_OUTPUT_TOKENS: "300"
};