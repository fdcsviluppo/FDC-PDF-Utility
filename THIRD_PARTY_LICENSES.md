# Componenti di terze parti / Third-party components

FDC PDF Utility è distribuito con licenza **GNU AGPL-3.0** (vedi `LICENSE`) e utilizza i componenti seguenti,
ciascuno soggetto alla propria licenza. L'elenco è indicativo: **verifica le licenze delle versioni effettivamente
incluse a ogni release** (ad esempio con `pip install pip-licenses` e poi `pip-licenses`).

| Componente | Uso | Licenza (indicativa) |
|---|---|---|
| [PyMuPDF / MuPDF](https://pymupdf.readthedocs.io) (Artifex) | lettura, modifica e rendering dei PDF | GNU AGPL-3.0 (esiste anche una licenza commerciale Artifex) |
| [pdf2docx](https://pypi.org/project/pdf2docx/) | conversione PDF → Word | GPL-3.0 |
| [Pillow](https://python-pillow.org) | gestione immagini | HPND |
| [pytesseract](https://pypi.org/project/pytesseract/) | collegamento a Tesseract | Apache-2.0 |
| [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) e dati lingua (tessdata_fast) | riconoscimento del testo (OCR), scaricato dall'installer | Apache-2.0 |
| [Argos Translate](https://github.com/argosopentech/argos-translate) | traduzione locale | MIT |
| [CTranslate2](https://github.com/OpenNMT/CTranslate2), [SentencePiece](https://github.com/google/sentencepiece) | motore dei modelli di traduzione | MIT / Apache-2.0 |
| Modelli di traduzione Argos | scaricati al primo utilizzo o dall'installer | licenze open source dei singoli modelli (controlla la pagina di ciascun modello) |
| [PyInstaller](https://pyinstaller.org) | creazione dell'eseguibile | GPL-2.0-or-later con eccezione per i programmi creati |
| Python, Tcl/Tk | runtime | PSF License / licenza Tcl/Tk (BSD-like) |
| Microsoft Visual C++ Redistributable | runtime di Windows, scaricato dall'installer | licenza Microsoft (non ridistribuito dal progetto) |

Il testo completo delle licenze è disponibile nei pacchetti originali e sui rispettivi siti.
Marchi e nomi citati appartengono ai rispettivi proprietari.
