# FDC PDF Utility

Gestione completa dei documenti PDF **in locale**: unisci, dividi, comprimi, converti (PDF ↔ Word, PDF ↔ immagini),
proteggi/sblocca con password, OCR, numerazione pagine e traduzione offline (IT/EN/FR/ES/RU).
Interfaccia in italiano e inglese, temi chiaro/scuro/alto contrasto.

*Complete local PDF toolkit for Windows: merge, split, compress, convert, protect/unlock, OCR, page numbering and offline translation.*

## Download e installazione (Windows 64 bit)

1. Scarica `FDC_PDF_Utility_Setup_<versione>.exe` dalla pagina [Releases](../../releases).
2. (Consigliato) Controlla che l'impronta SHA-256 del file coincida con quella indicata nella release
   (`certutil -hashfile FDC_PDF_Utility_Setup_<versione>.exe SHA256`).
3. Avvia il setup, leggi e accetta i Termini. Il setup installa il programma e **scarica da solo** i componenti
   che servono (serve internet): Microsoft Visual C++ Runtime, Tesseract OCR con i dati lingua IT/EN/FR/ES/RU e,
   se lasci la casella spuntata, i modelli di traduzione offline.
4. Windows SmartScreen o l'antivirus possono mostrare un avviso perché il programma non è firmato digitalmente:
   è un comportamento comune per i programmi indipendenti. Verifica l'impronta SHA-256 prima di procedere.

Senza internet il programma si installa lo stesso, ma OCR e traduzione funzioneranno solo dopo aver installato i componenti.

## Privacy

Tutte le elaborazioni avvengono sul tuo computer. Il programma non invia automaticamente file o dati personali
allo sviluppatore. Internet serve solo per scaricare i componenti (installer, modelli di traduzione) e aprire
i collegamenti che scegli tu.

## Termini d'uso e responsabilità

L'uso del programma è **sotto la piena responsabilità dell'utente**, che deve rispettare diritto d'autore, riservatezza
e normativa sulla protezione dei dati relativi ai documenti elaborati. Il software è fornito **"così com'è" (as is)**,
senza garanzie di alcun tipo: lo sviluppatore non risponde di perdita o danneggiamento di file, blocchi, malfunzionamenti
o altri danni derivanti dall'uso. Conserva sempre una copia dei file originali. La password di un PDF protetto non è
recuperabile. Testo completo: finestra *Termini & Privacy* del programma o `installer/TERMINI_IT.txt`.

## Licenza

Software libero sotto licenza **GNU AGPL-3.0-or-later** (vedi [LICENSE](LICENSE)), come richiesto dalle librerie
PyMuPDF e pdf2docx. Componenti di terze parti: [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md).
Il nome "FDC PDF Utility", il logo e l'icona sono marchi/segni distintivi di FDC Sviluppo e non sono concessi in licenza:
se pubblichi una versione modificata, usa un nome e un'icona diversi.

## Contributi e segnalazioni

Segnalazioni e proposte: [Issues](../../issues). Chi invia contributi accetta che siano rilasciati con la stessa
licenza del progetto (AGPL-3.0-or-later). Gli invii non sono garantiti di essere accettati.

## Compilare dal sorgente

Requisiti: Windows 64 bit, Python 3.11 o 3.12 (64 bit), [Inno Setup 6.3+](https://jrsoftware.org/isinfo.php).
Metti `icona.ico` e `splash_logo.png` accanto a `FDC_PDF_Utility.py`, poi esegui `build.bat`:
installa le librerie, crea l'eseguibile con PyInstaller e l'installer in `release/`.
La versione si cambia solo in `APP_VERSION` dentro `FDC_PDF_Utility.py`.
