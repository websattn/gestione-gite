# 🚀 CLASP Quick Reference & Commands Memo

Memo sintetico dei comandi essenziali per la gestione locale del progetto Google Apps Script con `clasp` via Node.js localizzato.

---

## 🛠️ Comandi Principali (Workflow Quotidiano)

Tutti i comandi vanno eseguiti dalla cartella radice del progetto:

| Azione | Comando `npx` | Shortcut `npm` | Note |
| :--- | :--- | :--- | :--- |
| **Scaricare codice da Apps Script** | `npx clasp pull` | `npm run pull` | Sovrascrive i file locali con la versione cloud |
| **Inviare modifiche a Apps Script** | `npx clasp push` | `npm run push` | Carica il codice locale sul cloud |
| **Inviare in tempo reale (Watch)** | `npx clasp push --watch` | `npm run watch` | Sincronizza automaticamente ogni salvataggio |
| **Verificare stato modifiche** | `npx clasp status` | `npm run status` | Mostra quali file verranno caricati o ignorati |
| **Aprire l'editor nel browser** | `npx clasp open` | `npm run open` | Apre direttamente il progetto su Google Apps Script |
| **Login Google** | `npx clasp login` | — | Autenticazione (se la sessione scade) |

---

## 📁 Struttura della Cartella Locale

```text
mio-progetto-script/
├── node_modules/         # Dipendenze locali (clasp risiede qui)
├── package.json          # Configurazione Node e script veloci (npm run)
├── package-lock.json     # Lockfile delle dipendenze Node
├── .clasp.json           # Collegamento al progetto Google (ID Script e rootDir)
├── .claspignore          # File da NON caricare su Apps Script
├── README.md / MEMO.md   # Documentazione locale
└── src/ (oppure root)    # I tuoi file di codice (.js o .ts)
