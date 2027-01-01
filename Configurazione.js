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
   * Questo è il clone al 15/12/2026
   */
  // MASTER_SPREADSHEET_ID: "1XMWYQ7stIzIL6PvzH14W2thVnrumpQT-Iz1BCT3cCAY",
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
  COL_CATEGORIA: "Categoria",
  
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

const CALENDARI_CATEGORIA = {
  "escursione sociale del mercoledì": "4505455077e719f0db39c04698471ff473cdc731c55dd67d73b5f9f5b9641da9@group.calendar.google.com",
  "escursione sociale del gruppo giovani": "8adf2a91711da0011ea946d1919d33b34ca22c72cdf223a6f871b5258a00b818@group.calendar.google.com",
  "escursione sociale della domenica": "69aaace1e0413714ba651a0e8f16c705a01d930d9e1cda93ef8e8d4f265d304e@group.calendar.google.com",
  "escursione sociale del gruppo montagna per tutti/e": "6da7c317c2f37c2be46418b5aa2f4559ce4f8f871e425b9373d6ed093b95dc44@group.calendar.google.com",
  "SAT Cultura: le serate del martedì": "161e5ae40998b31e809d46421f76f1777494d1a0139b1bf4fa1c9ff68cae40b1@group.calendar.google.com",
  "attività commissione botanica": "c7621907cc43ad82e2ee95d6faa48ff69cd08df8f1cad2d6b5eaf6df04dfe764@group.calendar.google.com",
  "alpinismo giovanile": "18980d69728ef2b4a8dcdb58d8a7adaa72a7d63564dbac2d6430c2f7f9864325@group.calendar.google.com",
  "trekking": "c06809cc1746660eacb35586903c2fc3309df21b89f25b205aa275a1ddbefba5@group.calendar.google.com"
};