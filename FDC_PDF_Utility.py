# -*- coding: utf-8 -*-
"""FDC PDF Utility 2.1 — gestione PDF 100% locale (unisci, dividi, comprimi, converti,
proteggi, OCR, numera, traduci). Interfaccia Tkinter con temi, IT/EN e pulsanti di pulizia.

Copyright (C) 2026 FDC Sviluppo

Questo programma è software libero: puoi ridistribuirlo e/o modificarlo secondo i termini della
GNU Affero General Public License pubblicata dalla Free Software Foundation, versione 3 della
licenza o (a tua scelta) qualsiasi versione successiva.

Questo programma è distribuito nella speranza che sia utile, ma SENZA ALCUNA GARANZIA; senza
nemmeno la garanzia implicita di COMMERCIABILITÀ o IDONEITÀ PER UNO SCOPO PARTICOLARE.
Vedi la GNU Affero General Public License per maggiori dettagli: https://www.gnu.org/licenses/agpl-3.0.html

This program is free software: you can redistribute it and/or modify it under the terms of the
GNU Affero General Public License as published by the Free Software Foundation, either version 3
of the License, or (at your option) any later version. This program is distributed WITHOUT ANY
WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
"""

import ctypes
import importlib.util
import io
import json
import logging
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import warnings
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from logging.handlers import RotatingFileHandler
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk

warnings.filterwarnings("ignore", category=FutureWarning)

# Librerie pesanti: NON vengono importate qui (rallenterebbero l'avvio prima ancora di mostrare qualcosa).
# load_libraries() le carica mentre è visibile la schermata di avvio; pdf2docx e argostranslate al primo uso.
pymupdf = Image = ImageOps = ImageTk = pytesseract = None
HAS_PYTESSERACT = False
HAS_PDF2DOCX = importlib.util.find_spec("pdf2docx") is not None      # controllo veloce, senza importare
HAS_ARGOS = importlib.util.find_spec("argostranslate") is not None
_LIBS_LOADED = False


def load_libraries(progress=None):
    """Importa le librerie necessarie all'avvio. `progress(chiave, percentuale)` può essere chiamata da un thread."""
    global pymupdf, Image, ImageOps, ImageTk, pytesseract, HAS_PYTESSERACT, _LIBS_LOADED
    if _LIBS_LOADED:
        return

    def step(key, pct):
        if progress:
            progress(key, pct)
    step("libs", 12)
    from PIL import Image as _Image, ImageOps as _ImageOps, ImageTk as _ImageTk
    Image, ImageOps, ImageTk = _Image, _ImageOps, _ImageTk
    step("libs", 30)
    import pymupdf as _pymupdf
    pymupdf = _pymupdf
    step("ocr", 55)
    try:
        import pytesseract as _pytesseract
        pytesseract, HAS_PYTESSERACT = _pytesseract, True
    except ImportError:
        HAS_PYTESSERACT = False
    _LIBS_LOADED = True


def _fatal_import(exc):
    """Messaggio chiaro (invece di un traceback) se manca una dipendenza obbligatoria."""
    try:
        if tk._default_root is None:
            tk.Tk().withdraw()
        messagebox.showerror("FDC PDF Utility",
                             f"Libreria mancante: {getattr(exc, 'name', exc)}\n\nInstalla con:\n  pip install pymupdf pdf2docx pillow pytesseract")
    finally:
        sys.exit(1)


APP_NAME = "FDC PDF Utility"
APP_VERSION = "2.1"
SPLASH_SECONDS = 3.0
APP_CREDIT = "FDC PDF Utility"
URL_SITO = "https://fdcsviluppo.github.io"
URL_PAYPAL = "https://www.paypal.com/paypalme/fdcsviluppo"
URL_KOFI = "https://ko-fi.com/fdcsviluppo"
URL_REPO = "https://github.com/fdcsviluppo/FDC-PDF-Utility"      # <-- verifica che sia l'indirizzo reale del repository
URL_ISSUES = URL_REPO + "/issues"
TERMS_VERSION = "2026-12"      # cambia questo valore quando modifichi i Termini: gli utenti dovranno riaccettarli

UI_FONT = "Segoe UI"  # sostituito all'avvio con un font realmente disponibile
log = logging.getLogger("fdc")


# ============================================================================
# TEMI
# ============================================================================
THEMES = {
    "light": dict(
        bg_app="#eef2f6", bg_header="#0f2942", bg_card="#ffffff", bg_sub="#e2e8f0",
        fg="#0f172a", fg_muted="#334155", accent="#0284c7", on_accent="#ffffff",
        neutral_bg="#e2e8f0", neutral_fg="#0f172a", border="#cbd5e1",
        input_bg="#f8fafc", input_fg="#0f172a", header_fg="#ffffff", header_sub="#cbd5e1",
        ok="#16a34a", warn="#d97706", err="#dc2626", btn_header="#1e3a5f", hc=False,
    ),
    "dark": dict(
        bg_app="#111827", bg_header="#0f2942", bg_card="#1e293b", bg_sub="#273549",
        fg="#f1f5f9", fg_muted="#7dd3fc", accent="#38bdf8", on_accent="#061322",
        neutral_bg="#334155", neutral_fg="#f8fafc", border="#3b4d66",
        input_bg="#0f172a", input_fg="#ffffff", header_fg="#ffffff", header_sub="#cbd5e1",
        ok="#22c55e", warn="#f59e0b", err="#f87171", btn_header="#1e3a5f", hc=False,
    ),
    "hc": dict(
        bg_app="#000000", bg_header="#050505", bg_card="#0b0b0b", bg_sub="#17202a",
        fg="#ffffff", fg_muted="#7dd3fc", accent="#38bdf8", on_accent="#000000",
        neutral_bg="#1e293b", neutral_fg="#ffffff", border="#94a3b8",
        input_bg="#0f172a", input_fg="#ffffff", header_fg="#38bdf8", header_sub="#e2e8f0",
        ok="#4ade80", warn="#fbbf24", err="#f87171", btn_header="#111827", hc=True,
    ),
}


# ============================================================================
# TRADUZIONI INTERFACCIA (tutte le stringhe visibili, anche messaggi e dialoghi)
# ============================================================================
TERMS_IT = """TERMINI E CONDIZIONI D'USO E INFORMATIVA PRIVACY — FDC PDF Utility

1. Natura del software e licenza
FDC PDF Utility è un'applicazione desktop gratuita di FDC Sviluppo ("lo sviluppatore") per l'elaborazione locale di documenti PDF. È software libero, rilasciato con licenza GNU Affero General Public License v3.0 (AGPL-3.0): puoi usarlo, studiarlo, modificarlo e ridistribuirlo secondo i termini di tale licenza. Il codice sorgente è disponibile su {repo}. Il programma utilizza componenti di terze parti (tra cui PyMuPDF, pdf2docx, Tesseract OCR, Argos Translate, Pillow) distribuiti con le rispettive licenze, elencate nel file THIRD_PARTY_LICENSES.

2. Responsabilità dell'utente
L'utente è l'unico responsabile dell'uso del programma e dei file che elabora. L'utente dichiara di avere il diritto di elaborare i documenti (unire, dividere, modificare, convertire, tradurre, riconoscere il testo, proteggere o sbloccare) e si impegna a rispettare il diritto d'autore, la riservatezza e la normativa sulla protezione dei dati personali (incluso il GDPR) relativi ai contenuti dei documenti. È vietato usare il programma per aggirare protezioni di documenti di cui non si ha legittima disponibilità o per qualsiasi scopo illecito. Lo sviluppatore non risponde in alcun modo dell'uso improprio o illecito del programma.

3. Software fornito "così com'è" (as is)
Il programma è fornito "così com'è" e "come disponibile", senza garanzie di alcun tipo, esplicite o implicite, comprese a titolo esemplificativo le garanzie di commerciabilità, di idoneità a uno scopo particolare, di assenza di errori, di funzionamento continuo e di compatibilità con altri software. I risultati di conversione, OCR e traduzione automatica possono contenere errori: l'utente deve sempre verificarli prima di usarli, soprattutto in ambito legale, medico, fiscale o professionale.

4. Limitazione di responsabilità
Nei limiti massimi consentiti dalla legge applicabile, lo sviluppatore non è responsabile di alcun danno diretto, indiretto, accidentale o consequenziale derivante dall'uso o dall'impossibilità di usare il programma, inclusi a titolo esemplificativo: perdita, danneggiamento o sovrascrittura di file e dati; blocchi o malfunzionamenti del programma o del computer; interruzioni di attività; mancato guadagno; divulgazione di informazioni. La password con cui si protegge un PDF non è recuperabile: se viene dimenticata o smarrita il documento può diventare inaccessibile. L'utente è tenuto a conservare sempre copie di backup dei file originali. Nulla in questi termini esclude o limita responsabilità che per legge non possano essere escluse o limitate.

5. Privacy e trattamento dei dati
Tutte le operazioni (unione, rotazione, divisione, compressione, conversione in Word o immagini, protezione o sblocco con password, OCR, numerazione e traduzione locale) avvengono sul computer dell'utente. Il programma non invia automaticamente file o dati personali allo sviluppatore. Un file di log tecnico (fdc.log) viene scritto solo in locale, nella cartella delle impostazioni dell'utente. La connessione a internet serve solo per: installare o aggiornare i componenti necessari (installer), scaricare i modelli linguistici del traduttore, aprire collegamenti esterni su richiesta dell'utente. Per tali download valgono i termini e le informative dei rispettivi fornitori (ad esempio GitHub e Microsoft).

6. Componenti di terze parti
L'installer può scaricare componenti di terze parti (ad esempio Tesseract OCR e relativi dati linguistici, Microsoft Visual C++ Redistributable, modelli di traduzione open source). Tali componenti sono forniti dai rispettivi autori con le proprie licenze e senza alcuna responsabilità dello sviluppatore.

7. Supporto volontario
Il programma è gratuito. Le donazioni volontarie sui canali indicati nell'app sono liberalità: non costituiscono corrispettivo e non danno diritto a garanzie, assistenza o funzionalità specifiche.

8. Accettazione
Usando il programma l'utente dichiara di aver letto e accettato questi termini. Chi non li accetta deve smettere di usare il programma e disinstallarlo.
""".replace("{repo}", URL_REPO)

TERMS_EN = """TERMS OF USE AND PRIVACY NOTICE — FDC PDF Utility

1. Nature of the software and license
FDC PDF Utility is a free desktop application by FDC Sviluppo ("the developer") for local processing of PDF documents. It is free software released under the GNU Affero General Public License v3.0 (AGPL-3.0): you may use, study, modify and redistribute it under the terms of that license. The source code is available at {repo}. The program uses third-party components (including PyMuPDF, pdf2docx, Tesseract OCR, Argos Translate, Pillow) distributed under their own licenses, listed in the THIRD_PARTY_LICENSES file.

2. User responsibility
The user is solely responsible for the use of the program and for the files processed with it. The user declares to have the right to process the documents (merge, split, edit, convert, translate, recognize text, protect or unlock) and agrees to comply with copyright, confidentiality and personal-data protection laws (including the GDPR) concerning the content of the documents. The program must not be used to circumvent protections on documents the user is not legitimately entitled to handle, or for any unlawful purpose. The developer is in no way responsible for improper or unlawful use of the program.

3. Software provided "as is"
The program is provided "as is" and "as available", without warranties of any kind, express or implied, including without limitation warranties of merchantability, fitness for a particular purpose, absence of errors, uninterrupted operation and compatibility with other software. Conversion, OCR and machine-translation results may contain errors: the user must always verify them before use, especially in legal, medical, tax or professional contexts.

4. Limitation of liability
To the maximum extent permitted by applicable law, the developer shall not be liable for any direct, indirect, incidental or consequential damage arising from the use of, or inability to use, the program, including without limitation: loss, corruption or overwriting of files and data; crashes or malfunctions of the program or of the computer; business interruption; loss of profit; disclosure of information. The password used to protect a PDF cannot be recovered: if it is forgotten or lost, the document may become inaccessible. The user must always keep backup copies of the original files. Nothing in these terms excludes or limits liability that cannot be excluded or limited by law.

5. Privacy and data processing
All operations (merge, rotate, split, compress, conversion to Word or images, password protection or unlock, OCR, page numbering and local translation) take place on the user's computer. The program does not automatically send files or personal data to the developer. A technical log file (fdc.log) is written locally only, in the user's settings folder. Internet access is used only to: install or update the required components (installer), download the translator's language models, and open external links at the user's request. For those downloads the terms and privacy notices of the respective providers apply (for example GitHub and Microsoft).

6. Third-party components
The installer may download third-party components (for example Tesseract OCR and its language data, Microsoft Visual C++ Redistributable, open-source translation models). Such components are provided by their authors under their own licenses and without any responsibility of the developer.

7. Voluntary support
The program is free. Voluntary donations on the channels listed in the app are gifts: they are not a payment for the software and do not entitle the donor to warranties, support or specific features.

8. Acceptance
By using the program the user declares to have read and accepted these terms. Whoever does not accept them must stop using the program and uninstall it.
""".replace("{repo}", URL_REPO)

TRANSLATIONS = {
    "it": {
        "app_sub": "Gestione completa documenti PDF in locale — Veloci, sicuri e accessibili",
        "btn_settings": "⚙ Impostazioni", "btn_privacy": "📜 Termini & Privacy", "btn_support": "💙 Supporta il progetto",
        "tab_1": "1. Unisci & Word", "tab_2": "2. Dividi / Pagine", "tab_3": "3. Comprimi",
        "tab_4": "4. PDF ↔ Immagini", "tab_5": "5. Proteggi / Sblocca",
        "tab_6": "6. OCR & Numerazione", "tab_7": "7. Traduttore (EN/FR/ES/RU)",
        "ready": "Pronto.", "footer_local": "Elaborazione locale sul tuo PC",
        "list_header": "Elenco file PDF da unire (o seleziona 1 file per convertirlo in Word):",
        "prev_header": "Anteprima prima pagina",
        "prev_placeholder": "Seleziona un file dalla lista\nper visualizzare l'anteprima",
        "page_rot_info": "Pagine file: {pages}  |  Rotazione: {rot}°", "page_rot_empty": "Pagine file: -  |  Rotazione: 0°",
        "btn_rotate": "⟳ Ruota (+90°)", "btn_up": "▲ Su", "btn_down": "▼ Giù", "total_pages": "PAGINE TOTALI: {total}",
        "btn_add_pdf": "+ Aggiungi PDF", "btn_remove": "✕ Rimuovi", "btn_to_word": "📝 Converti in Word",
        "btn_open_pdf": "📂 Apri ultimo PDF unito", "btn_open_docx": "📂 Apri ultimo Word (.docx)",
        "btn_merge_all": "UNISCI TUTTI I PDF IN UN UNICO FILE",
        "split_1": "1. Seleziona il file PDF su cui lavorare", "btn_choose_pdf": "📂 Scegli file PDF...",
        "no_file": "Nessun file selezionato", "split_2": "2. Scegli l'operazione da eseguire sulle pagine",
        "rb_extract": "Estrai solo le pagine indicate in un nuovo PDF (es. 1-3, 5, 8-10)",
        "rb_delete": "Elimina le pagine indicate e salva il resto del PDF (es. 2, 4-6)",
        "rb_single": "Dividi ogni pagina in un file PDF separato (1 pagina per file)",
        "lbl_range": "Intervallo pagine (numeri separati da virgola o trattino):",
        "lbl_range_hint": "Esempio: 1-3, 5, 10  (la numerazione parte da pagina 1)",
        "btn_open_split": "📂 Apri ultimo PDF / cartella generata", "split_prev_hdr": "Anteprima pagine documento",
        "split_prev_ph": "Seleziona un PDF a sinistra\nper sfogliare le pagine", "page_counter": "Pagina: {cur} / {tot}",
        "btn_prev": "◀ Prec.", "btn_next": "Succ. ▶", "btn_exec_split": "ESEGUI OPERAZIONE SULLE PAGINE",
        "comp_1": "1. Seleziona il file PDF da comprimere", "comp_2": "2. Scegli il livello di compressione",
        "comp_light": "Leggera — Pulizia struttura e compressione flussi (qualità immagini invariata)",
        "comp_med": "Media (Consigliata) — Ottimizza flussi e ricampiona immagini > 150 DPI (JPEG 75%)",
        "comp_high": "Alta — Massimo risparmio per invio/allegati: immagini > 96 DPI (JPEG 55%)",
        "comp_stats": "Originale: {orig}   |   Compressa: {comp}   |   Risparmio: {save}",
        "comp_stats_empty": "Dimensione originale: -   |   Dimensione compressa: -   |   Risparmio: -",
        "btn_open_comp": "📂 Apri ultimo PDF compresso", "btn_compress": "COMPRIMI PDF SELEZIONATO",
        "p2i_hdr": "PDF → Immagini (esporta pagine)", "no_pdf_sel": "Nessun PDF selezionato",
        "lbl_fmt": "Formato:", "lbl_dpi": "Risoluzione:", "lbl_p2i_pages": "Pagine da esportare:",
        "rb_p2i_all": "Tutte le pagine", "rb_p2i_sel": "Pagina o intervallo (es. 4 oppure 1-3, 6):",
        "btn_exp_img": "🖼️ ESPORTA PAGINE IN IMMAGINI", "btn_open_img_dir": "📂 Apri cartella immagini",
        "i2p_hdr": "Immagini → PDF (combina in un documento)", "btn_add_imgs": "+ Aggiungi img",
        "chk_fit_a4": "Adatta le immagini alla pagina A4 (altrimenti dimensione originale)",
        "btn_create_pdf_img": "📄 CREA PDF DALLE IMMAGINI", "btn_open_i2p": "📂 Apri ultimo PDF da img",
        "sec_1": "1. Seleziona il file PDF", "sec_2": "2. Scegli operazione e password",
        "rb_protect": "Proteggi PDF con password (cifratura AES-256)",
        "rb_unlock": "Sblocca PDF protetto (rimuove la password e salva copia aperta)",
        "lbl_pwd1": "Password:", "lbl_pwd2": "Conferma password:", "chk_show_pwd": "Mostra password",
        "btn_open_sec": "📂 Apri ultimo PDF elaborato", "btn_exec_sec": "APPLICA PROTEZIONE / SBLOCCA PDF",
        "ocr_hdr": "OCR Immagine / Scansione → Testo & PDF Ricercabile", "btn_choose_ocr": "🖼️ Scegli immagine o PDF...",
        "lbl_ocr_lang": "Lingua OCR:", "btn_ocr_text_only": "📝 ESTRAI SOLO TESTO",
        "btn_run_ocr": "🔍 RILEVA TESTO & SALVA PDF RICERCABILE", "btn_open_ocr": "📂 Apri ultimo PDF OCR",
        "num_hdr": "Numerazione Pagine PDF", "btn_choose_num": "📂 Scegli PDF da numerare...", "lbl_num_pos": "Posizione:",
        "pos_bottom_center": "In basso al centro", "pos_bottom_right": "In basso a destra",
        "pos_bottom_left": "In basso a sinistra", "pos_top_right": "In alto a destra", "lbl_num_fmt": "Formato:",
        "fmt_n": "1", "fmt_n_of_t": "1 / N", "fmt_pag_n_di_t": "Pag. 1 di N",
        "chk_skip_first": "Salta prima pagina (copertina)", "btn_run_num": "🔢 APPLICA NUMERAZIONE PAGINE",
        "btn_open_num": "📂 Apri ultimo PDF numerato",
        "tr_hdr": "Traduttore Documenti / Testi (Italiano · Inglese · Francese · Spagnolo · Russo)",
        "btn_load_tr_file": "📂 Carica PDF, Word o TXT...", "lbl_detected_lang": "Lingua rilevata: {lang}",
        "lbl_src_lang": "Da:", "lbl_target_lang": "Traduci in:", "lbl_tr_mode": "Stile:",
        "tr_mode_full": "Fedele", "tr_mode_clean": "Pulita e scorrevole",
        "btn_run_tr": "🌐 TRADUCI TESTO", "btn_save_tr_pdf": "📄 SALVA TRADUZIONE IN PDF",
        "btn_open_tr_pdf": "📂 Apri ultimo PDF tradotto",
        "settings_title": "Impostazioni", "set_theme": "Tema visivo", "theme_light": "Chiaro", "theme_dark": "Scuro",
        "theme_hc": "Alto Contrasto", "set_lang": "Lingua interfaccia", "lang_it": "Italiano", "lang_en": "English",
        "set_font": "Dimensione carattere (layout protetto)", "btn_save_close": "Salva e Chiudi",
        # --- nuovi ---
        "btn_clear": "🧹 Pulisci pagina", "btn_clear_all": "🧹 Pulisci tutto", "btn_manual": "📖 Manuale", "manual_title": "Manuale utente",
        "tab_s1": "1. Unisci", "tab_s2": "2. Pagine", "tab_s3": "3. Comprimi", "tab_s4": "4. Immagini", "tab_s5": "5. Sicurezza",
        "tab_s6": "6. OCR", "tab_s7": "7. Traduci",
        "st_engine": "Caricamento del motore di traduzione (solo la prima volta, può richiedere qualche secondo)...", "btn_clear_list": "🗑 Svuota lista",
        "btn_copy": "📋 Copia", "btn_paste": "📥 Incolla", "btn_clear_text": "✖ Cancella", "btn_save_txt": "💾 Salva TXT",
        "btn_swap": "⇄ Inverti", "btn_close": "Chiudi", "btn_reject": "Rifiuta ed Esci", "btn_accept": "Accetta e Continua",
        "lang_auto": "Auto", "pages_abbr": "pag.", "terms_title": "Termini di Utilizzo & Informativa Privacy",
        "terms_chk": "Ho letto e accetto i Termini e Condizioni e l'Informativa Privacy", "terms_body": TERMS_IT,
        "support_title": "Info & Supporto",
        "support_text": "Se questo strumento ti è utile, puoi supportare lo sviluppo\ndi nuove applicazioni gratuite o visitare il portale ufficiale:",
        "support_site": "🌐 Visita il sito FDC Sviluppo", "support_paypal": "💙 Supporta su PayPal (@fdcsviluppo)",
        "support_kofi": "☕ Offri un caffè su Ko-fi (ko-fi.com/fdcsviluppo)", "support_mail": "🐞 Segnala un problema (GitHub)", "support_src": "💻 Codice sorgente (GitHub)",
        "support_lic": "Licenza AGPL-3.0 · software libero, fornito \"così com'è\", senza garanzie.",
        "d_done": "Completato", "d_error": "Errore", "d_warn": "Attenzione", "d_confirm": "Conferma",
        "d_protected": "PDF protetto", "d_range": "Intervallo non valido",
        "m_busy": "Un'operazione è già in corso: attendi che termini.",
        "m_select_pdf": "Seleziona prima un file PDF.", "m_select_list_pdf": "Seleziona prima un file PDF dalla lista.",
        "m_add_pdf": "Aggiungi almeno un file PDF.", "m_add_img": "Aggiungi almeno un'immagine.",
        "m_pwd_prompt": "Il PDF «{name}» è protetto da password.\nInseriscila per aprirlo:",
        "m_pwd_wrong": "La password inserita non è valida.", "m_pwd_missing": "Inserisci una password.",
        "m_pwd_mismatch": "Le password non coincidono.", "m_already_prot": "Il PDF è già protetto da password.",
        "m_protected": "Il PDF è protetto da password: sbloccalo prima (scheda 5) o inserisci la password.",
        "m_same_file": "Il file di destinazione coincide con l'originale.\nScegli un nome diverso.",
        "m_del_all": "Non puoi eliminare tutte le pagine.",
        "m_confirm_clear_list": "Svuotare l'intera lista dei file?",
        "m_confirm_clear_all": "Pulire tutte le schede e azzerare risultati, file e testi?",
        "m_cleared": "Pagina pulita.", "m_cleared_all": "Tutte le schede sono state pulite.",
        "m_text_empty": "Inserisci o carica del testo da tradurre.",
        "m_no_translation": "Non c'è ancora alcun testo tradotto da salvare.", "m_nothing_text": "Non c'è testo da copiare o salvare.",
        "m_copied": "Testo copiato negli appunti.", "m_saved": "File salvato.",
        "m_lib_missing": "Libreria mancante: {lib}\nInstallala con:  pip install {lib}",
        "m_tess_missing": "Tesseract-OCR non trovato: installalo e riprova.",
        "m_ocr_pick": "Seleziona prima un'immagine o un PDF scansione.",
        "m_quit_busy": "Un'operazione è ancora in corso. Uscire comunque?",
        "m_doc_legacy": "Formato .doc: il testo estratto potrebbe essere incompleto. Meglio salvarlo come .docx.",
        "m_tr_same": "Lingua di origine e di destinazione coincidono ({code}).",
        "m_font_missing": "Per salvare testo in cirillico nel PDF serve un font con questi caratteri (ad esempio Arial), che non è stato trovato sul PC.",
        "m_ocr_lang_missing": "Dati lingua OCR non installati: {langs}.\nReinstalla Tesseract selezionando la lingua tra quelle aggiuntive (es. Russian), oppure copia il file .traineddata nella cartella tessdata.",
        "m_tr_model": "Impossibile preparare il modello {src} → {dst}.\nVerifica la connessione internet per il primo download.",
        "e_range_empty": "Inserisci almeno un numero o intervallo di pagine (es. 1-3, 5).",
        "e_range_invalid": "Intervallo non valido: '{part}'.", "e_range_out": "Intervallo '{part}' fuori dai limiti (1 - {max}).",
        "e_page_out": "Pagina {n} fuori dai limiti (1 - {max}).",
        "st_merge": "Unione dei file PDF in corso...", "st_word": "Conversione in Word (.docx) in corso...",
        "st_pages": "Elaborazione pagine PDF in corso...", "st_split": "Divisione in pagine singole in corso...",
        "st_comp": "Compressione PDF in corso...", "st_p2i": "Esportazione pagine in {fmt} ({dpi} DPI)...",
        "st_i2p": "Creazione PDF dalle immagini in corso...", "st_protect": "Protezione PDF in corso...",
        "st_unlock": "Sblocco PDF in corso...", "st_ocr": "Riconoscimento testo OCR ({lang}) in corso...",
        "st_num": "Numerazione pagine in corso...", "st_translate": "Traduzione locale in corso...",
        "st_model": "Scaricamento modello {src} → {dst} (solo la prima volta)...",
        "ok_merge": "Unione PDF completata con successo!", "ok_word": "Conversione in Word (.docx) completata!",
        "ok_pages": "Nuovo file PDF salvato con successo!", "ok_split": "Create {n} pagine PDF separate!",
        "ok_comp": "Originale: {orig}  →  Compresso: {comp}  ({delta})", "comp_same": "Il file era già ottimizzato: salvata una copia invariata.",
        "ok_p2i": "Esportate {n} immagini {fmt}!", "ok_i2p": "PDF creato dalle immagini!",
        "ok_protect": "PDF protetto salvato!", "ok_unlock": "PDF sbloccato e salvato!",
        "ok_ocr_text": "Estrazione testo OCR completata!", "ok_ocr_pdf": "Testo estratto e PDF ricercabile salvato!",
        "ok_num": "Numerazione pagine applicata al PDF!", "ok_tr": "Traduzione completata ({src} → {dst})!",
        "ok_tr_pdf": "PDF della traduzione salvato!",
        "ocr_none": "(Nessun testo leggibile rilevato nell'immagine/pagina)", "ocr_fallback": "Nota: usata lingua Tesseract '{lang}'",
        "prev_error": "Errore anteprima:\n{err}", "ctx_clear_list": "Svuota lista",
        "ft_pdf": "File PDF", "ft_images": "Immagini", "ft_img_pdf": "Immagini e PDF", "ft_word": "Documento Word",
        "ft_docs": "PDF, Word e Testo", "ft_txt": "File di testo", "ttl_dest_dir": "Scegli cartella di destinazione",
        "ttl_img_dir": "Scegli cartella immagini",
    },
    "en": {
        "app_sub": "Complete local PDF document management — Fast, private and accessible",
        "btn_settings": "⚙ Settings", "btn_privacy": "📜 Terms & Privacy", "btn_support": "💙 Support Project",
        "tab_1": "1. Merge & Word", "tab_2": "2. Split / Pages", "tab_3": "3. Compress",
        "tab_4": "4. PDF ↔ Images", "tab_5": "5. Protect / Unlock",
        "tab_6": "6. OCR & Numbering", "tab_7": "7. Translator (EN/FR/ES/RU)",
        "ready": "Ready.", "footer_local": "Local processing on your PC",
        "list_header": "PDF files to merge (or select 1 file to convert to Word):",
        "prev_header": "First page preview",
        "prev_placeholder": "Select a file from the list\nto view the preview",
        "page_rot_info": "Pages: {pages}  |  Rotation: {rot}°", "page_rot_empty": "Pages: -  |  Rotation: 0°",
        "btn_rotate": "⟳ Rotate (+90°)", "btn_up": "▲ Up", "btn_down": "▼ Down", "total_pages": "TOTAL PAGES: {total}",
        "btn_add_pdf": "+ Add PDF", "btn_remove": "✕ Remove", "btn_to_word": "📝 Convert to Word",
        "btn_open_pdf": "📂 Open last merged PDF", "btn_open_docx": "📂 Open last Word (.docx)",
        "btn_merge_all": "MERGE ALL PDFs INTO ONE FILE",
        "split_1": "1. Select the PDF file to process", "btn_choose_pdf": "📂 Choose PDF file...",
        "no_file": "No file selected", "split_2": "2. Choose the page operation",
        "rb_extract": "Extract only specified pages into a new PDF (e.g. 1-3, 5, 8-10)",
        "rb_delete": "Delete specified pages and save remaining PDF (e.g. 2, 4-6)",
        "rb_single": "Split every page into a separate PDF file (1 page per file)",
        "lbl_range": "Page range (comma-separated numbers or ranges):",
        "lbl_range_hint": "Example: 1-3, 5, 10  (page numbering starts at 1)",
        "btn_open_split": "📂 Open last PDF / output folder", "split_prev_hdr": "Document page preview",
        "split_prev_ph": "Select a PDF on the left\nto browse pages", "page_counter": "Page: {cur} / {tot}",
        "btn_prev": "◀ Prev.", "btn_next": "Next ▶", "btn_exec_split": "RUN PAGE OPERATION",
        "comp_1": "1. Select the PDF file to compress", "comp_2": "2. Choose compression level",
        "comp_light": "Light — Structure cleanup and stream compression (image quality unchanged)",
        "comp_med": "Medium (Recommended) — Optimize streams & downsample images > 150 DPI (JPEG 75%)",
        "comp_high": "High — Maximum size reduction for sharing: images > 96 DPI (JPEG 55%)",
        "comp_stats": "Original: {orig}   |   Compressed: {comp}   |   Savings: {save}",
        "comp_stats_empty": "Original size: -   |   Compressed size: -   |   Savings: -",
        "btn_open_comp": "📂 Open last compressed PDF", "btn_compress": "COMPRESS SELECTED PDF",
        "p2i_hdr": "PDF → Images (export pages)", "no_pdf_sel": "No PDF selected",
        "lbl_fmt": "Format:", "lbl_dpi": "Resolution:", "lbl_p2i_pages": "Pages to export:",
        "rb_p2i_all": "All pages", "rb_p2i_sel": "Page or range (e.g. 4 or 1-3, 6):",
        "btn_exp_img": "🖼️ EXPORT PAGES AS IMAGES", "btn_open_img_dir": "📂 Open image folder",
        "i2p_hdr": "Images → PDF (combine into document)", "btn_add_imgs": "+ Add imgs",
        "chk_fit_a4": "Fit images to A4 page (otherwise keep original size)",
        "btn_create_pdf_img": "📄 CREATE PDF FROM IMAGES", "btn_open_i2p": "📂 Open last image PDF",
        "sec_1": "1. Select PDF file", "sec_2": "2. Choose operation and password",
        "rb_protect": "Protect PDF with password (AES-256 encryption)",
        "rb_unlock": "Unlock protected PDF (remove password and save open copy)",
        "lbl_pwd1": "Password:", "lbl_pwd2": "Confirm password:", "chk_show_pwd": "Show password",
        "btn_open_sec": "📂 Open last processed PDF", "btn_exec_sec": "APPLY PROTECTION / UNLOCK PDF",
        "ocr_hdr": "Image / Scan OCR → Text & Searchable PDF", "btn_choose_ocr": "🖼️ Choose image or PDF...",
        "lbl_ocr_lang": "OCR Language:", "btn_ocr_text_only": "📝 EXTRACT TEXT ONLY",
        "btn_run_ocr": "🔍 DETECT TEXT & SAVE SEARCHABLE PDF", "btn_open_ocr": "📂 Open last OCR PDF",
        "num_hdr": "PDF Page Numbering", "btn_choose_num": "📂 Choose PDF to number...", "lbl_num_pos": "Position:",
        "pos_bottom_center": "Bottom center", "pos_bottom_right": "Bottom right",
        "pos_bottom_left": "Bottom left", "pos_top_right": "Top right", "lbl_num_fmt": "Format:",
        "fmt_n": "1", "fmt_n_of_t": "1 / N", "fmt_pag_n_di_t": "Page 1 of N",
        "chk_skip_first": "Skip first page (cover)", "btn_run_num": "🔢 APPLY PAGE NUMBERING",
        "btn_open_num": "📂 Open last numbered PDF",
        "tr_hdr": "Document / Text Translator (Italian · English · French · Spanish · Russian)",
        "btn_load_tr_file": "📂 Load PDF, Word or TXT...", "lbl_detected_lang": "Detected language: {lang}",
        "lbl_src_lang": "From:", "lbl_target_lang": "Translate to:", "lbl_tr_mode": "Style:",
        "tr_mode_full": "Faithful", "tr_mode_clean": "Clean & smooth",
        "btn_run_tr": "🌐 TRANSLATE TEXT", "btn_save_tr_pdf": "📄 SAVE TRANSLATION AS PDF",
        "btn_open_tr_pdf": "📂 Open last translated PDF",
        "settings_title": "Settings", "set_theme": "Visual theme", "theme_light": "Light", "theme_dark": "Dark",
        "theme_hc": "High Contrast", "set_lang": "Interface language", "lang_it": "Italiano", "lang_en": "English",
        "set_font": "Font size (layout protected)", "btn_save_close": "Save & Close",
        # --- new ---
        "btn_clear": "🧹 Clear page", "btn_clear_all": "🧹 Clear all", "btn_manual": "📖 Manual", "manual_title": "User Manual",
        "tab_s1": "1. Merge", "tab_s2": "2. Pages", "tab_s3": "3. Compress", "tab_s4": "4. Images", "tab_s5": "5. Security",
        "tab_s6": "6. OCR", "tab_s7": "7. Translate",
        "st_engine": "Loading the translation engine (first time only, may take a few seconds)...", "btn_clear_list": "🗑 Empty list",
        "btn_copy": "📋 Copy", "btn_paste": "📥 Paste", "btn_clear_text": "✖ Clear", "btn_save_txt": "💾 Save TXT",
        "btn_swap": "⇄ Swap", "btn_close": "Close", "btn_reject": "Decline & Exit", "btn_accept": "Accept & Continue",
        "lang_auto": "Auto", "pages_abbr": "pg.", "terms_title": "Terms of Use & Privacy Notice",
        "terms_chk": "I have read and accept the Terms and Conditions and the Privacy Notice", "terms_body": TERMS_EN,
        "support_title": "Info & Support",
        "support_text": "If you find this tool useful, you can support the development\nof new free applications or visit the official website:",
        "support_site": "🌐 Visit the FDC Sviluppo website", "support_paypal": "💙 Support on PayPal (@fdcsviluppo)",
        "support_kofi": "☕ Buy me a coffee on Ko-fi (ko-fi.com/fdcsviluppo)", "support_mail": "🐞 Report an issue (GitHub)", "support_src": "💻 Source code (GitHub)",
        "support_lic": "AGPL-3.0 license · free software, provided \"as is\", without warranty.",
        "d_done": "Done", "d_error": "Error", "d_warn": "Warning", "d_confirm": "Confirm",
        "d_protected": "Protected PDF", "d_range": "Invalid range",
        "m_busy": "Another operation is already running: please wait.",
        "m_select_pdf": "Select a PDF file first.", "m_select_list_pdf": "Select a PDF file from the list first.",
        "m_add_pdf": "Add at least one PDF file.", "m_add_img": "Add at least one image.",
        "m_pwd_prompt": "The PDF “{name}” is password-protected.\nEnter the password to open it:",
        "m_pwd_wrong": "The password is not valid.", "m_pwd_missing": "Enter a password.",
        "m_pwd_mismatch": "The passwords do not match.", "m_already_prot": "The PDF is already password-protected.",
        "m_protected": "The PDF is password-protected: unlock it first (tab 5) or enter the password.",
        "m_same_file": "The destination file is the same as the source.\nChoose a different name.",
        "m_del_all": "You cannot delete all pages.",
        "m_confirm_clear_list": "Empty the whole file list?",
        "m_confirm_clear_all": "Clear all tabs and reset results, files and texts?",
        "m_cleared": "Page cleared.", "m_cleared_all": "All tabs have been cleared.",
        "m_text_empty": "Enter or load some text to translate.",
        "m_no_translation": "There is no translated text to save yet.", "m_nothing_text": "There is no text to copy or save.",
        "m_copied": "Text copied to clipboard.", "m_saved": "File saved.",
        "m_lib_missing": "Missing library: {lib}\nInstall it with:  pip install {lib}",
        "m_tess_missing": "Tesseract-OCR not found: install it and try again.",
        "m_ocr_pick": "Select an image or a scanned PDF first.",
        "m_quit_busy": "An operation is still running. Quit anyway?",
        "m_doc_legacy": "Legacy .doc format: extracted text may be incomplete. Better save it as .docx.",
        "m_tr_same": "Source and target languages are the same ({code}).",
        "m_font_missing": "To save Cyrillic text in the PDF a font with those characters is needed (e.g. Arial), but none was found on this PC.",
        "m_ocr_lang_missing": "OCR language data not installed: {langs}.\nReinstall Tesseract selecting the language among the additional ones (e.g. Russian), or copy the .traineddata file into the tessdata folder.",
        "m_tr_model": "Could not prepare the {src} → {dst} model.\nCheck your internet connection for the first download.",
        "e_range_empty": "Enter at least one page number or range (e.g. 1-3, 5).",
        "e_range_invalid": "Invalid range: '{part}'.", "e_range_out": "Range '{part}' is out of bounds (1 - {max}).",
        "e_page_out": "Page {n} is out of bounds (1 - {max}).",
        "st_merge": "Merging PDF files...", "st_word": "Converting to Word (.docx)...",
        "st_pages": "Processing PDF pages...", "st_split": "Splitting into single pages...",
        "st_comp": "Compressing PDF...", "st_p2i": "Exporting pages as {fmt} ({dpi} DPI)...",
        "st_i2p": "Creating PDF from images...", "st_protect": "Protecting PDF...",
        "st_unlock": "Unlocking PDF...", "st_ocr": "Running OCR text recognition ({lang})...",
        "st_num": "Numbering pages...", "st_translate": "Local translation in progress...",
        "st_model": "Downloading model {src} → {dst} (first time only)...",
        "ok_merge": "PDF merge completed successfully!", "ok_word": "Conversion to Word (.docx) completed!",
        "ok_pages": "New PDF file saved successfully!", "ok_split": "Created {n} separate PDF pages!",
        "ok_comp": "Original: {orig}  →  Compressed: {comp}  ({delta})", "comp_same": "The file was already optimized: an unchanged copy was saved.",
        "ok_p2i": "Exported {n} {fmt} images!", "ok_i2p": "PDF created from images!",
        "ok_protect": "Protected PDF saved!", "ok_unlock": "PDF unlocked and saved!",
        "ok_ocr_text": "OCR text extraction completed!", "ok_ocr_pdf": "Text extracted and searchable PDF saved!",
        "ok_num": "Page numbering applied to the PDF!", "ok_tr": "Translation completed ({src} → {dst})!",
        "ok_tr_pdf": "Translation PDF saved!",
        "ocr_none": "(No readable text detected in the image/page)", "ocr_fallback": "Note: Tesseract language '{lang}' was used",
        "prev_error": "Preview error:\n{err}", "ctx_clear_list": "Empty list",
        "ft_pdf": "PDF files", "ft_images": "Images", "ft_img_pdf": "Images and PDF", "ft_word": "Word document",
        "ft_docs": "PDF, Word and Text", "ft_txt": "Text files", "ttl_dest_dir": "Choose destination folder",
        "ttl_img_dir": "Choose image folder",
    },
}


# ============================================================================
# MANUALE UTENTE  (righe: "## " sottotitolo, "• " elenco, "1. " passo, "! " consiglio, altro = paragrafo)
# ============================================================================
def _m(title, body):
    return title, [ln.rstrip() for ln in body.strip("\n").split("\n")]


MANUAL = {
    "it": [
        _m("Introduzione", """
FDC PDF Utility elabora i tuoi PDF interamente sul tuo computer: nessun file viene inviato online.
## Com'è fatta la finestra
• In alto: il titolo e i pulsanti 🧹 Pulisci tutto, 📖 Manuale, ⚙ Impostazioni, 📜 Termini & Privacy, 💙 Supporta il progetto.
• Al centro: 7 schede, una per ogni funzione (Unisci & Word, Dividi, Comprimi, PDF ↔ Immagini, Proteggi, OCR & Numerazione, Traduttore).
• In basso: barra di stato con barra di avanzamento. Le notifiche colorate compaiono in basso a destra (verde = riuscito, arancione = attenzione).
## Regole valide in tutte le schede
• I file originali non vengono mai modificati: ogni operazione chiede dove salvare il risultato. Non si può salvare sopra il file di origine.
• 🧹 Pulisci pagina azzera file, campi, anteprime e pulsanti "Apri ultimo…" di quella scheda. I file già salvati su disco non vengono toccati.
• 🧹 Pulisci tutto (in alto) fa lo stesso su tutte le schede e dimentica le password inserite.
• 📂 Apri ultimo… si attiva dopo ogni operazione e apre il file o la cartella appena creati.
• Si può eseguire una sola operazione alla volta: se ne avvii un'altra mentre una è in corso compare un avviso.
• PDF protetti da password: quando li aggiungi o li scegli il programma chiede la password.
## Sito ufficiale
Aggiornamenti, nuove versioni e altri programmi gratuiti si trovano su https://fdcsviluppo.github.io (il link è anche in basso a destra nella finestra).
! Consiglio: conserva sempre una copia di backup dei documenti importanti.
"""),
        _m("1. Unisci & Word", """
Unisce più PDF in uno solo, ruota i file e converte un PDF in Word (.docx).
## Unire più PDF
1. Clicca + Aggiungi PDF e scegli uno o più file (puoi selezionarne molti insieme).
2. Clicca un file nell'elenco: a destra vedi l'anteprima della prima pagina, il numero di pagine e la rotazione.
3. Usa ▲ Su e ▼ Giù per decidere l'ordine finale.
4. Se un file è girato male premi ⟳ Ruota (+90°): ogni clic aggiunge 90°.
5. Per togliere un file usa ✕ Rimuovi (o il tasto Canc). 🗑 Svuota lista toglie tutto.
6. Premi UNISCI TUTTI I PDF IN UN UNICO FILE e scegli nome e cartella.
7. Alla fine usa 📂 Apri ultimo PDF unito.
## Convertire un PDF in Word
1. Seleziona UN file nell'elenco.
2. Premi 📝 Converti in Word e scegli dove salvare il .docx.
3. Apri il risultato con 📂 Apri ultimo Word.
! Funziona meglio con PDF che contengono testo vero. Per le scansioni usa prima l'OCR (scheda 6). Impaginazioni complesse possono richiedere qualche ritocco in Word.
## Menu tasto destro
Sull'elenco: aggiungi, rimuovi, ruota, converti in Word, svuota lista.
"""),
        _m("2. Dividi / Pagine", """
Estrae pagine, elimina pagine o divide il PDF in tanti file da una pagina.
1. Premi 📂 Scegli file PDF. A destra puoi sfogliare le pagine con ◀ Prec. e Succ. ▶.
2. Scegli l'operazione:
• Estrai solo le pagine indicate in un nuovo PDF.
• Elimina le pagine indicate e salva il resto.
• Dividi ogni pagina in un file separato.
3. Per Estrai/Elimina scrivi le pagine nel campo, ad esempio 1-3, 5, 8-10 (la numerazione parte da 1).
4. Premi ESEGUI OPERAZIONE SULLE PAGINE e scegli il nome del file (o la cartella, per le pagine singole: nome_pag_001.pdf, nome_pag_002.pdf…).
! L'ordine che scrivi viene rispettato: "3, 1" produce prima la pagina 3 e poi la 1. Non puoi eliminare tutte le pagine.
"""),
        _m("3. Comprimi", """
Riduce il peso di un PDF, ideale per email e allegati.
1. Premi 📂 Scegli file PDF: vedi pagine e dimensione.
2. Scegli il livello:
• Leggera: pulisce la struttura e comprime i flussi, qualità delle immagini invariata.
• Media (consigliata): ricampiona le immagini oltre 150 DPI con JPEG 75%.
• Alta: massimo risparmio, immagini oltre 96 DPI con JPEG 55%.
3. Premi COMPRIMI PDF SELEZIONATO e scegli dove salvare.
4. Il riquadro mostra dimensione originale, compressa e risparmio.
! Se il file non può essere ridotto (è già ottimizzato) il programma salva una copia identica: il risultato non è mai più grande dell'originale. I PDF con molte foto sono quelli che si riducono di più. Per l'invio via email prova prima Media.
"""),
        _m("4. PDF ↔ Immagini", """
Due strumenti affiancati: a sinistra PDF → Immagini, a destra Immagini → PDF.
## PDF → Immagini
1. Scegli il PDF con 📂 Scegli file PDF.
2. Formato: PNG (massima qualità, file più grandi) oppure JPG (più leggero).
3. Risoluzione: 100, 150, 200 o 300 DPI (più alta = più nitida e più pesante).
4. Pagine: tutte, oppure una pagina/intervallo (es. 4 oppure 1-3, 6).
5. Premi 🖼️ ESPORTA PAGINE IN IMMAGINI e scegli la cartella. I file si chiamano nome_pag_001.png, ecc.
6. 📂 Apri cartella immagini mostra il risultato.
## Immagini → PDF
1. + Aggiungi img: PNG, JPG, BMP, WEBP, TIFF, GIF.
2. Ordina con ▲ Su / ▼ Giù, togli con ✕ Rimuovi.
3. Opzione "Adatta le immagini alla pagina A4": ogni immagine va su una pagina A4 (verticale o orizzontale in base alla foto). Senza la spunta le pagine hanno la dimensione originale dell'immagine.
4. Premi 📄 CREA PDF DALLE IMMAGINI e scegli dove salvare.
! Le foto scattate con lo smartphone vengono raddrizzate automaticamente.
"""),
        _m("5. Proteggi / Sblocca", """
Aggiunge una password a un PDF oppure la rimuove.
## Proteggere
1. Scegli il PDF.
2. Seleziona "Proteggi PDF con password (AES-256)".
3. Scrivi la password due volte. Con "Mostra password" puoi controllare cosa hai digitato.
4. Premi APPLICA PROTEZIONE / SBLOCCA PDF e salva: si crea una copia cifrata, l'originale resta com'è.
Il PDF protetto si può stampare e copiare, ma serve la password per aprirlo.
! Se dimentichi la password non è possibile recuperarla. Annotala in un posto sicuro.
## Sbloccare
1. Scegli il PDF protetto (il programma passa da solo alla modalità Sblocca).
2. Scrivi la password nel primo campo.
3. Premi APPLICA… e salva: otterrai una copia senza password.
Serve conoscere la password: il programma non forza i PDF protetti.
"""),
        _m("6. OCR & Numerazione", """
A sinistra l'OCR (da scansione a testo), a destra la numerazione delle pagine.
## OCR: riconoscere il testo
Richiede Tesseract-OCR installato sul PC (con le lingue italiano e inglese, più il russo se ti serve) e la libreria pytesseract.
1. Premi 🖼️ Scegli immagine o PDF e seleziona la scansione o la foto.
2. Scegli la lingua: IT+EN, IT, EN, FR, ES, RU o RU+EN (le lingue devono essere installate in Tesseract).
3. 📝 ESTRAI SOLO TESTO mostra il testo nell'area sottostante.
4. 🔍 RILEVA TESTO & SALVA PDF RICERCABILE crea anche un nuovo PDF in cui il testo si può cercare e selezionare.
5. Sotto l'area di testo: 📋 Copia, ✖ Cancella, 💾 Salva TXT.
! Risultati migliori con scansioni nitide, dritte e a circa 300 DPI. Se la lingua scelta non è installata, il programma usa quella disponibile e te lo segnala.
## Numerazione pagine
1. Scegli il PDF da numerare.
2. Posizione: in basso al centro, a destra, a sinistra oppure in alto a destra.
3. Formato: 1, 1 / N oppure Pag. 1 di N.
4. "Salta prima pagina (copertina)": la copertina non viene numerata e la numerazione parte da 1 dalla seconda pagina.
5. Premi 🔢 APPLICA NUMERAZIONE PAGINE e salva. Funziona correttamente anche sulle pagine ruotate.
"""),
        _m("7. Traduttore", """
Traduce testi e documenti tra italiano, inglese, francese, spagnolo e russo, senza inviare nulla online.
La prima volta che usi una coppia di lingue il programma scarica il modello (serve internet, una sola volta); poi lavora offline.
1. Scrivi o incolla il testo a sinistra (📥 Incolla), oppure premi 📂 Carica PDF, Word o TXT.
2. "Da": lascia AUTO per far riconoscere la lingua (vedi "Lingua rilevata") oppure sceglila tu.
3. "Traduci in": EN, FR, ES, IT o RU.
4. Stile:
• Fedele: mantiene gli a capo del testo originale.
• Pulita e scorrevole: unisce le righe spezzate tipiche dei PDF e toglie i trattini di sillabazione.
5. Premi 🌐 TRADUCI TESTO: la barra di avanzamento mostra i paragrafi tradotti.
6. A destra trovi il risultato: 📋 Copia, 💾 Salva TXT oppure 📄 SALVA TRADUZIONE IN PDF.
## Altri comandi
• ⇄ Inverti scambia le lingue e porta la traduzione a sinistra (utile per ritradurre o controllare).
• Se lingua di origine e di destinazione coincidono compare un avviso.
! La traduzione automatica è un buon aiuto ma può sbagliare: rileggi sempre i documenti importanti. I file .doc vecchio formato vengono letti in modo approssimativo: meglio salvarli come .docx.
"""),
        _m("Impostazioni e scorciatoie", """
## ⚙ Impostazioni
• Tema visivo: Chiaro, Scuro o Alto Contrasto.
• Lingua interfaccia: Italiano o English (cambia anche questo manuale).
• Dimensione carattere da 9 a 15 (il layout è protetto).
Premi Salva e Chiudi: le scelte vengono applicate subito e ricordate al prossimo avvio.
## Scorciatoie
• F1: apre questo manuale.
• Canc: rimuove il file selezionato nell'elenco della scheda 1.
• Tab, Spazio e Invio: usano i pulsanti da tastiera (il pulsante attivo ha un bordo evidenziato).
• Tasto destro sull'elenco della scheda 1: menu rapido.
• Trascina la linea di divisione tra due pannelli per ridimensionarli.
## Finestra piccola
Se riduci la finestra, i pulsanti in alto vanno su una seconda riga e le schede si restringono: nessun comando viene nascosto. Per lavorare meglio ingrandisci la finestra.
"""),
        _m("Risoluzione problemi", """
• "Tesseract non trovato": installa Tesseract-OCR per Windows (con i dati lingua ita ed eng) e riavvia il programma.
• "Dati lingua OCR non installati" (ad esempio per il russo): reinstalla Tesseract selezionando Russian tra le lingue aggiuntive, oppure copia rus.traineddata nella cartella tessdata.
• Traduzione in russo da salvare in PDF: serve sul PC un font con caratteri cirillici (Arial su Windows è già presente).
• "Libreria mancante: …": installa il pacchetto indicato con pip install nome (ad esempio argostranslate, pytesseract, pdf2docx).
• "Il PDF è protetto": inserisci la password quando viene richiesta, oppure sbloccalo nella scheda 5.
• "Il file di destinazione coincide con l'originale": scegli un nome diverso per il risultato.
• Il PDF compresso ha la stessa dimensione: era già ottimizzato.
• Il Word ha un'impaginazione strana: se il PDF è una scansione fai prima l'OCR; altrimenti ritocca il documento in Word.
• L'anteprima non appare: il PDF potrebbe essere danneggiato; prova a ripararlo con la scheda 3 (livello Leggera).
• Traduzione che non parte: alla prima volta serve internet per scaricare il modello della coppia di lingue.
## Segnalazioni e assistenza
Per segnalare un problema, un errore o proporre un miglioramento usa il canale ufficiale: premi 💙 Supporta il progetto e poi 🐞 Segnala un problema (GitHub): si apre la pagina delle segnalazioni. Descrivi cosa stavi facendo e, se puoi, aggiungi uno screenshot (non allegare documenti riservati).
Novità, aggiornamenti e altri programmi: https://fdcsviluppo.github.io
"""),
    ],
    "en": [
        _m("Introduction", """
FDC PDF Utility processes your PDFs entirely on your computer: no file is sent online.
## How the window is laid out
• Top: the title and the buttons 🧹 Clear all, 📖 Manual, ⚙ Settings, 📜 Terms & Privacy, 💙 Support Project.
• Middle: 7 tabs, one per feature (Merge & Word, Split, Compress, PDF ↔ Images, Protect, OCR & Numbering, Translator).
• Bottom: status bar with progress bar. Coloured notifications appear at the bottom right (green = success, orange = attention).
## Rules that apply to every tab
• Original files are never modified: every operation asks where to save the result. You cannot save over the source file.
• 🧹 Clear page resets files, fields, previews and "Open last…" buttons of that tab. Files already saved on disk are not touched.
• 🧹 Clear all (top) does the same on every tab and forgets any password you entered.
• 📂 Open last… becomes active after each operation and opens the file or folder just created.
• Only one operation can run at a time: starting another while one is running shows a notice.
• Password-protected PDFs: the program asks for the password when you add or choose them.
## Official website
Updates, new versions and other free programs are available at https://fdcsviluppo.github.io (the link is also at the bottom right of the window).
! Tip: always keep a backup copy of important documents.
"""),
        _m("1. Merge & Word", """
Merges several PDFs into one, rotates files and converts a PDF to Word (.docx).
## Merging PDFs
1. Click + Add PDF and choose one or more files (you can select many at once).
2. Click a file in the list: on the right you see the first-page preview, page count and rotation.
3. Use ▲ Up and ▼ Down to set the final order.
4. If a file is the wrong way round press ⟳ Rotate (+90°): each click adds 90°.
5. To remove a file use ✕ Remove (or the Delete key). 🗑 Empty list removes everything.
6. Press MERGE ALL PDFs INTO ONE FILE and choose a name and folder.
7. Finally use 📂 Open last merged PDF.
## Converting a PDF to Word
1. Select ONE file in the list.
2. Press 📝 Convert to Word and choose where to save the .docx.
3. Open the result with 📂 Open last Word.
! Works best with PDFs that contain real text. For scans, run OCR first (tab 6). Complex layouts may need some touch-ups in Word.
## Right-click menu
On the list: add, remove, rotate, convert to Word, empty list.
"""),
        _m("2. Split / Pages", """
Extracts pages, deletes pages or splits the PDF into one-page files.
1. Press 📂 Choose PDF file. On the right you can browse pages with ◀ Prev. and Next ▶.
2. Choose the operation:
• Extract only the specified pages into a new PDF.
• Delete the specified pages and save the rest.
• Split every page into a separate file.
3. For Extract/Delete type the pages in the field, e.g. 1-3, 5, 8-10 (numbering starts at 1).
4. Press RUN PAGE OPERATION and choose the file name (or the folder, for single pages: name_pag_001.pdf, name_pag_002.pdf…).
! The order you type is respected: "3, 1" produces page 3 first, then page 1. You cannot delete all pages.
"""),
        _m("3. Compress", """
Reduces PDF size, ideal for email and attachments.
1. Press 📂 Choose PDF file: you see pages and size.
2. Choose the level:
• Light: cleans the structure and compresses streams, image quality unchanged.
• Medium (recommended): downsamples images above 150 DPI using JPEG 75%.
• High: maximum saving, images above 96 DPI using JPEG 55%.
3. Press COMPRESS SELECTED PDF and choose where to save.
4. The box shows original size, compressed size and savings.
! If the file cannot be reduced (already optimized) the program saves an identical copy: the result is never larger than the original. PDFs with many photos shrink the most. For email try Medium first.
"""),
        _m("4. PDF ↔ Images", """
Two tools side by side: PDF → Images on the left, Images → PDF on the right.
## PDF → Images
1. Choose the PDF with 📂 Choose PDF file.
2. Format: PNG (best quality, larger files) or JPG (lighter).
3. Resolution: 100, 150, 200 or 300 DPI (higher = sharper and heavier).
4. Pages: all, or a page/range (e.g. 4 or 1-3, 6).
5. Press 🖼️ EXPORT PAGES AS IMAGES and choose the folder. Files are named name_pag_001.png, etc.
6. 📂 Open image folder shows the result.
## Images → PDF
1. + Add imgs: PNG, JPG, BMP, WEBP, TIFF, GIF.
2. Reorder with ▲ Up / ▼ Down, remove with ✕ Remove.
3. Option "Fit images to A4 page": each image goes on an A4 page (portrait or landscape depending on the photo). Without the tick, pages have the image's original size.
4. Press 📄 CREATE PDF FROM IMAGES and choose where to save.
! Photos taken with a smartphone are straightened automatically.
"""),
        _m("5. Protect / Unlock", """
Adds a password to a PDF or removes it.
## Protecting
1. Choose the PDF.
2. Select "Protect PDF with password (AES-256)".
3. Type the password twice. "Show password" lets you check what you typed.
4. Press APPLY PROTECTION / UNLOCK PDF and save: an encrypted copy is created, the original stays as it is.
The protected PDF can be printed and copied, but the password is needed to open it.
! If you forget the password it cannot be recovered. Write it down in a safe place.
## Unlocking
1. Choose the protected PDF (the program switches to Unlock mode by itself).
2. Type the password in the first field.
3. Press APPLY… and save: you get a copy without a password.
You must know the password: the program does not crack protected PDFs.
"""),
        _m("6. OCR & Numbering", """
OCR (scan to text) on the left, page numbering on the right.
## OCR: recognizing text
Requires Tesseract-OCR installed on the PC (with Italian and English language data, plus Russian if you need it) and the pytesseract library.
1. Press 🖼️ Choose image or PDF and select the scan or photo.
2. Choose the language: IT+EN, IT, EN, FR, ES, RU or RU+EN (the languages must be installed in Tesseract).
3. 📝 EXTRACT TEXT ONLY shows the text in the area below.
4. 🔍 DETECT TEXT & SAVE SEARCHABLE PDF also creates a new PDF where text can be searched and selected.
5. Under the text area: 📋 Copy, ✖ Clear, 💾 Save TXT.
! Best results with sharp, straight scans at about 300 DPI. If the chosen language is not installed, the program uses the available one and tells you.
## Page numbering
1. Choose the PDF to number.
2. Position: bottom centre, right, left, or top right.
3. Format: 1, 1 / N or Page 1 of N.
4. "Skip first page (cover)": the cover is not numbered and numbering starts at 1 on the second page.
5. Press 🔢 APPLY PAGE NUMBERING and save. It also works correctly on rotated pages.
"""),
        _m("7. Translator", """
Translates texts and documents between Italian, English, French, Spanish and Russian, without sending anything online.
The first time you use a language pair the program downloads the model (internet needed, once only); after that it works offline.
1. Type or paste text on the left (📥 Paste), or press 📂 Load PDF, Word or TXT.
2. "From": leave AUTO to detect the language (see "Detected language") or choose it yourself.
3. "Translate to": EN, FR, ES, IT or RU.
4. Style:
• Faithful: keeps the line breaks of the original text.
• Clean & smooth: joins the broken lines typical of PDFs and removes hyphenation.
5. Press 🌐 TRANSLATE TEXT: the progress bar shows translated paragraphs.
6. The result appears on the right: 📋 Copy, 💾 Save TXT or 📄 SAVE TRANSLATION AS PDF.
## Other controls
• ⇄ Swap exchanges the languages and moves the translation to the left (handy to translate back and check).
• If source and target languages are the same a notice appears.
! Machine translation is a good aid but can be wrong: always proofread important documents. Legacy .doc files are read only approximately: better save them as .docx.
"""),
        _m("Settings and shortcuts", """
## ⚙ Settings
• Visual theme: Light, Dark or High Contrast.
• Interface language: Italiano or English (this manual changes too).
• Font size from 9 to 15 (layout is protected).
Press Save & Close: choices are applied immediately and remembered at the next start.
## Shortcuts
• F1: opens this manual.
• Delete: removes the selected file in the tab 1 list.
• Tab, Space and Enter: use buttons from the keyboard (the active button has a highlighted border).
• Right-click on the tab 1 list: quick menu.
• Drag the dividing line between two panels to resize them.
## Small window
If you shrink the window, the top buttons move to a second row and the tabs get narrower: no command is hidden. For comfortable work, enlarge the window.
"""),
        _m("Troubleshooting", """
• "Tesseract not found": install Tesseract-OCR for Windows (with ita and eng language data) and restart the program.
• "OCR language data not installed" (for example for Russian): reinstall Tesseract selecting Russian among the additional languages, or copy rus.traineddata into the tessdata folder.
• Russian translation saved as PDF: a font with Cyrillic characters is needed on the PC (Arial is already present on Windows).
• "Missing library: …": install the named package with pip install name (for example argostranslate, pytesseract, pdf2docx).
• "The PDF is password-protected": enter the password when asked, or unlock it in tab 5.
• "The destination file is the same as the source": choose a different name for the result.
• The compressed PDF has the same size: it was already optimized.
• Word layout looks odd: if the PDF is a scan run OCR first; otherwise touch it up in Word.
• Preview does not appear: the PDF may be damaged; try repairing it with tab 3 (Light level).
• Translation does not start: the first time internet is needed to download the language-pair model.
## Reports and support
To report a problem, an error or suggest an improvement use the official channel: press 💙 Support Project and then 🐞 Report an issue (GitHub): the issues page opens. Describe what you were doing and, if you can, add a screenshot (do not attach confidential documents).
News, updates and other programs: https://fdcsviluppo.github.io
"""),
    ],
}


# ============================================================================
# UTILITÀ
# ============================================================================
class UserError(Exception):
    """Errore 'previsto' (input non valido): mostrato come avviso, non come crash."""


class RangeError(ValueError):
    def __init__(self, key, **kw):
        super().__init__(key)
        self.key, self.kw = key, kw


def _base_dirs():
    """Cartelle in cui cercare i file del programma (non dipende dalla cartella di lancio)."""
    here = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else None
    dirs = []
    for d in (getattr(sys, "_MEIPASS", None), here, os.path.dirname(sys.executable), os.getcwd()):
        if d and d not in dirs:
            dirs.append(d)
    return dirs


def resource_path(relative_path):
    dirs = _base_dirs()
    for d in dirs:
        p = os.path.join(d, relative_path)
        if os.path.exists(p):
            return p
    return os.path.join(dirs[0], relative_path)


def get_config_dir():
    if os.environ.get("APPDATA"):
        base = os.environ["APPDATA"]
    elif sys.platform == "darwin":
        base = os.path.expanduser("~/Library/Application Support")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.expanduser("~/.config")
    d = os.path.join(base, "FDC_PDF_Utility")
    os.makedirs(d, exist_ok=True)
    return d, base


def get_config_path():
    d, base = get_config_dir()
    new_cfg = os.path.join(d, "config.json")
    if not os.path.exists(new_cfg):
        for old_dir in ("FDC_PDF_Utilities", "FDC_PDF_Fix"):   # impostazioni delle versioni precedenti
            old_cfg = os.path.join(base, old_dir, "config.json")
            if os.path.exists(old_cfg):
                try:
                    shutil.copy2(old_cfg, new_cfg)
                except OSError:
                    pass
                break
    return new_cfg


def setup_logging():
    try:
        h = RotatingFileHandler(os.path.join(get_config_dir()[0], "fdc.log"), maxBytes=300_000, backupCount=1, encoding="utf-8")
        h.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        log.addHandler(h)
        log.setLevel(logging.INFO)
    except OSError:
        pass


def open_path(path):
    """Apre file o cartella con l'applicazione predefinita (Windows / macOS / Linux)."""
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def same_path(a, b):
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def configure_tesseract_path():
    if not HAS_PYTESSERACT:
        return False
    exe_dir = os.path.dirname(sys.executable)
    candidates = [
        os.path.join(exe_dir, "tesseract", "tesseract.exe"),        # inclusa accanto all'EXE installato
        resource_path("tesseract/tesseract.exe"),                    # inclusa nel pacchetto / nella cartella del .py
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",           # installazioni standard
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Programs\Tesseract-OCR\tesseract.exe"),
    ]
    for c in candidates:
        if c and os.path.exists(c):
            pytesseract.pytesseract.tesseract_cmd = c
            tessdata = os.path.join(os.path.dirname(c), "tessdata")
            if os.path.isdir(tessdata):
                os.environ["TESSDATA_PREFIX"] = tessdata
            return True
    found = shutil.which("tesseract")
    if found:
        pytesseract.pytesseract.tesseract_cmd = found
        return True
    return False


def resolve_tesseract_lang(requested):
    """Sceglie le lingue OCR realmente installate, evitando errori se manca un traineddata."""
    if not HAS_PYTESSERACT:
        return requested, False
    try:
        available = set(pytesseract.get_languages(config=""))
        if not available:
            return requested, False
        valid = [p for p in (x.strip() for x in requested.split("+")) if p in available]
        if valid:
            resolved = "+".join(valid)
            return resolved, resolved != requested
        return ("eng" if "eng" in available else sorted(available)[0]), True
    except Exception:
        return requested, False


def detect_language_code(text):
    """Rileva la lingua principale tra IT, EN, FR, ES (parole funzionali) e RU (alfabeto cirillico)."""
    if not text or not text.strip():
        return "IT"
    cyr, lat = len(re.findall(r"[а-яА-ЯёЁ]", text)), len(re.findall(r"[A-Za-zÀ-ÿ]", text))
    if cyr and cyr >= 0.3 * (cyr + lat):
        return "RU"
    low = " " + re.sub(r"[^a-zA-ZàèéìòóùçñáéíóúüÀÈÉÌÒÓÙÇÑÁÉÍÓÚÜ']+", " ", text.lower()) + " "
    words = {
        "FR": [" le ", " la ", " les ", " des ", " une ", " pour ", " dans ", " avec ", " est ", " sont ", " pas ", " sur ", " du ", " au "],
        "ES": [" el ", " los ", " las ", " una ", " para ", " por ", " con ", " del ", " qué ", " pero ", " más ", " como ", " página ", " texto "],
        "IT": [" il ", " lo ", " gli ", " una ", " per ", " con ", " della ", " delle ", " sono ", " che ", " non ", " più ", " del ", " di ", " pagina "],
        "EN": [" the ", " and ", " is ", " are ", " for ", " with ", " that ", " this ", " from ", " to ", " of ", " in ", " page "],
    }
    scores = {k: sum(low.count(w) for w in v) for k, v in words.items()}
    best = max(scores, key=scores.get)
    return best if scores[best] > 0 else "IT"


def extract_text_from_word_file(path):
    """Estrae testo da .docx (paragrafi, tabelle, tab, a capo) o .doc legacy (approssimato)."""
    if os.path.splitext(path)[1].lower() == ".docx":
        with zipfile.ZipFile(path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = []
        for p in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"):
            parts = []
            for node in p.iter():
                tag = node.tag.rsplit("}", 1)[-1]
                if tag == "t" and node.text:
                    parts.append(node.text)
                elif tag == "tab":
                    parts.append("\t")
                elif tag in ("br", "cr"):
                    parts.append("\n")
            line = "".join(parts).strip()
            if line:
                paragraphs.append(line)
        return "\n\n".join(paragraphs).strip()

    with open(path, "rb") as f:
        raw = f.read()
    pat = r"[A-Za-z0-9àèéìòóùçñáéíóúüÀÈÉÌÒÓÙÇÑÁÉÍÓÚÜ.,;:!?()'\-/ \n]{4,}"
    found = re.findall(pat, raw.decode("utf-16le", errors="ignore")) or re.findall(pat, raw.decode("latin-1", errors="ignore"))
    return "\n".join(s.strip() for s in found if s.strip()).strip()


def format_size(num_bytes):
    if num_bytes < 1024:
        return f"{num_bytes} B"
    kb = num_bytes / 1024
    return f"{kb:.1f} KB" if kb < 1024 else f"{kb / 1024:.2f} MB"


def parse_page_ranges(range_str, max_pages):
    """'1-3, 5, 8-10' -> [0,1,2,4,7,8,9] (indici 0-based, senza duplicati, ordine mantenuto)."""
    s = (range_str or "").replace("–", "-").replace("—", "-").replace(";", ",")
    parts = [p.strip() for p in s.split(",") if p.strip()]
    if not parts:
        raise RangeError("e_range_empty")
    out, seen = [], set()
    for part in parts:
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a < 1 or b > max_pages or a > b:
                raise RangeError("e_range_out", part=part, max=max_pages)
            rng = range(a - 1, b)
        elif part.isdigit():
            n = int(part)
            if n < 1 or n > max_pages:
                raise RangeError("e_page_out", n=n, max=max_pages)
            rng = [n - 1]
        else:
            raise RangeError("e_range_invalid", part=part)
        for p in rng:
            if p not in seen:
                seen.add(p)
                out.append(p)
    return out


_PDF_TEXT_MAP = str.maketrans({"’": "'", "‘": "'", "“": '"', "”": '"', "„": '"', "–": "-", "—": "-", "…": "...",
                               "\u00a0": " ", "\u200b": "", "\x0c": "\n", "\t": "    "})


class FontError(Exception):
    """Nessun font con caratteri non latini (es. cirillico) trovato sul PC."""


def _find_unicode_font():
    win = os.environ.get("WINDIR", r"C:\Windows")
    candidates = [
        resource_path("fonts/DejaVuSans.ttf"),
        os.path.join(win, "Fonts", "arial.ttf"), os.path.join(win, "Fonts", "segoeui.ttf"),
        os.path.join(win, "Fonts", "calibri.ttf"),
        "/Library/Fonts/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/dejavu/DejaVuSans.ttf",
    ]
    return next((c for c in candidates if os.path.exists(c)), None)


def write_text_pdf(text, out_path, fontsize=11, margin=50):
    """Scrive testo semplice su PDF A4 con a-capo e paginazione manuali: nessun testo viene perso.
    Per testo latino usa Helvetica; se ci sono caratteri oltre Latin-1 (es. russo) usa un font TrueType di sistema."""
    text = text.translate(_PDF_TEXT_MAP)
    font_path = None
    if any(ord(c) > 255 for c in text):
        font_path = _find_unicode_font()
        if not font_path:
            raise FontError()
    doc = pymupdf.open()
    try:
        w, h = pymupdf.paper_size("a4")
        lh, max_w = fontsize * 1.4, w - 2 * margin
        state = {"page": None, "y": 0.0}
        if font_path:
            ufont = pymupdf.Font(fontfile=font_path)
            fname = "FDCU"

            def length(s):
                return ufont.text_length(s, fontsize=fontsize)
        else:
            fname = "helv"

            def length(s):
                return pymupdf.get_text_length(s, fontname="helv", fontsize=fontsize)

        def emit(line):
            if state["page"] is None or state["y"] > h - margin:
                state["page"] = doc.new_page(width=w, height=h)
                state["y"] = margin + fontsize
                if font_path:
                    state["page"].insert_font(fontname=fname, fontfile=font_path)
            if line:
                state["page"].insert_text((margin, state["y"]), line, fontsize=fontsize, fontname=fname)
            state["y"] += lh

        for para in text.split("\n"):
            if not para.strip():
                emit("")
                continue
            line = ""
            for word in para.split(" "):
                while length(word) > max_w:  # parola più lunga di una riga: spezzala
                    cut = max(1, int(len(word) * max_w / length(word)) - 1)
                    if line:
                        emit(line)
                        line = ""
                    emit(word[:cut])
                    word = word[cut:]
                trial = f"{line} {word}" if line else word
                if length(trial) <= max_w:
                    line = trial
                else:
                    emit(line)
                    line = word
            emit(line)
        if font_path:
            try:
                doc.subset_fonts()  # alleggerisce il PDF (richiede fontTools, già presente con pdf2docx)
            except Exception:  # noqa: BLE001
                pass
        doc.save(out_path, garbage=4, deflate=True)
    finally:
        doc.close()


# ============================================================================
# WIDGET: PULSANTE ARROTONDATO (hover, pressione, focus da tastiera, stato disabilitato)
# ============================================================================
def _adjust_color(hex_color, factor):
    try:
        h = hex_color.lstrip("#")
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
        return "#{:02x}{:02x}{:02x}".format(*(min(255, max(0, int(c * factor))) for c in (r, g, b)))
    except (ValueError, IndexError):
        return hex_color


def _is_dark(hex_color):
    try:
        h = hex_color.lstrip("#")
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
        return (0.299 * r + 0.587 * g + 0.114 * b) < 140
    except (ValueError, IndexError):
        return True


class RoundedButton(tk.Canvas):
    def __init__(self, parent, text="", command=None, height=36, padx=16, font=None, parent_bg="#ffffff"):
        self._text, self._command, self._padx, self._h = text, command, padx, height
        self._font = font or (UI_FONT, 10, "bold")
        self._fobj = tkfont.Font(font=self._font)
        self._c = dict(bg="#0284c7", fg="#ffffff", border=None, dis_bg="#64748b", dis_fg="#e2e8f0", focus="#fbbf24")
        self._state, self._hover, self._pressed, self._focus = "normal", False, False, False
        super().__init__(parent, width=self._measure(), height=height, bg=parent_bg,
                         highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        self.bind("<Configure>", lambda e: self._redraw())
        self.bind("<Enter>", lambda e: self._set(hover=True))
        self.bind("<Leave>", lambda e: self._set(hover=False, pressed=False))
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<FocusIn>", lambda e: self._set(focus=True))
        self.bind("<FocusOut>", lambda e: self._set(focus=False))
        for k in ("<space>", "<Return>"):
            self.bind(k, lambda e: self.invoke())
        self._redraw()

    def _measure(self):
        return max(56, self._fobj.measure(self._text) + self._padx * 2 + int(self._h * 0.3))

    def _set(self, **kw):
        if self._state != "normal" and "focus" not in kw:
            return
        for k, v in kw.items():
            setattr(self, "_" + k, v)
        self._redraw()

    def _on_press(self, _e):
        if self._state == "normal":
            self.focus_set()
            self._set(pressed=True)

    def _on_release(self, e):
        was = self._pressed
        self._set(pressed=False)
        if was and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height():
            self.invoke()

    def invoke(self):
        if self._state == "normal" and callable(self._command):
            self._command()

    def set_style(self, colors=None, text=None, font=None, state=None, parent_bg=None):
        if colors:
            self._c.update(colors)
        if text is not None:
            self._text = text
        if font is not None:
            self._font = font
            self._fobj = tkfont.Font(font=font)
        if state is not None:
            self._state = state
            self.configure(cursor="hand2" if state == "normal" else "arrow")
        if parent_bg is not None:
            self.configure(bg=parent_bg)
        self.configure(width=self._measure(), height=self._h)
        self._redraw()

    def _round_rect(self, x1, y1, x2, y2, r, **kw):
        r = max(1, min(r, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2,
               x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1, x1 + r, y1]
        return self.create_polygon(pts, smooth=True, **kw)

    def _redraw(self):
        self.delete("all")
        w, h = max(12, self.winfo_width()), max(12, self.winfo_height())
        c = self._c
        if self._state == "disabled":
            fill, fg, outline = c["dis_bg"], c["dis_fg"], c["dis_bg"]
        else:
            fill = c["bg"]
            if self._pressed:
                fill = _adjust_color(fill, 0.8)
            elif self._hover:
                fill = _adjust_color(fill, 1.18 if _is_dark(fill) else 0.92)
            fg, outline = c["fg"], c["border"] or fill
        if self._focus and self._state == "normal":
            self._round_rect(1, 1, w - 1, h - 1, h / 2.0, fill="", outline=c["focus"], width=2)
        self._round_rect(4, 4, w - 4, h - 4, (h - 8) / 2.0, fill=fill, outline=outline)
        self.create_text(w / 2.0, h / 2.0, text=self._text, fill=fg, font=self._font)


# ============================================================================
# FINESTRE DI DIALOGO
# ============================================================================
class BaseDialog(tk.Toplevel):
    def __init__(self, parent, app, title_key, size, resizable=False):
        super().__init__(parent)
        self.app, self.P, self.t = app, app.pal, app._tr
        self.title(f"{APP_NAME} - {self.t(title_key)}")
        self.configure(bg=self.P["bg_app"])
        self.resizable(resizable, resizable)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(int(size[0] * app.sc), sw - 40), min(int(size[1] * app.sc), sh - 120)
        self._dw, self._dh = w, h
        parent.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 3
        x, y = max(0, min(x, sw - w)), max(0, min(y, sh - h - 70))
        self.geometry(f"{w}x{h}+{x}+{y}")
        ico = find_icon_path()
        if ico and sys.platform.startswith("win"):
            try:
                self.iconbitmap(ico)     # niente piuma di Python nei dialoghi
            except tk.TclError:
                pass
        self.transient(parent)

    def make_modal(self):
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_set()

    def btn(self, parent, text, cmd, variant="primary", on=None):
        return self.app.make_button(parent, text, cmd, variant, on or self.P["bg_app"], height=38)

    def title_label(self, text, size_add=4):
        return tk.Label(self, text=text, font=(UI_FONT, self.app.fs + size_add, "bold"),
                        bg=self.P["bg_app"], fg=self.P["accent"])


class SettingsDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, app, "settings_title", (520, 470))
        P, t = self.P, self.t
        self.title_label(t("settings_title"), 5).pack(pady=12, padx=20, anchor="w")
        card = tk.Frame(self, bg=P["bg_card"], highlightbackground=P["border"], highlightthickness=1, padx=18, pady=14)
        card.pack(fill="both", expand=True, padx=20, pady=8)

        def section(key, var, options, padx):
            tk.Label(card, text=t(key), font=(UI_FONT, 11, "bold"), bg=P["bg_card"], fg=P["fg"]).pack(anchor="w")
            row = tk.Frame(card, bg=P["bg_card"])
            row.pack(fill="x", pady=8)
            for val, k in options:
                tk.Radiobutton(row, text=t(k), variable=var, value=val, bg=P["bg_card"], fg=P["fg"],
                               selectcolor=P["bg_card"], activebackground=P["bg_card"], activeforeground=P["fg"],
                               font=(UI_FONT, 10)).pack(side="left", padx=padx)

        self.var_theme = tk.StringVar(value=app.theme)
        section("set_theme", self.var_theme, [("light", "theme_light"), ("dark", "theme_dark"), ("hc", "theme_hc")], 8)
        self.var_lang = tk.StringVar(value=app.lang)
        section("set_lang", self.var_lang, [("it", "lang_it"), ("en", "lang_en")], 12)
        tk.Label(card, text=t("set_font"), font=(UI_FONT, 11, "bold"), bg=P["bg_card"], fg=P["fg"]).pack(anchor="w")
        self.var_font = tk.IntVar(value=app.font_size)
        tk.Scale(card, from_=9, to=15, orient="horizontal", variable=self.var_font, bg=P["bg_card"], fg=P["fg"],
                 highlightthickness=0, troughcolor=P["bg_sub"], font=(UI_FONT, 10, "bold")).pack(fill="x", pady=6)
        self.btn(self, t("btn_save_close"), self._apply, "ok").pack(side="bottom", pady=12, before=card)
        self.make_modal()

    def _apply(self):
        a = self.app
        a.theme, a.lang, a.font_size = self.var_theme.get(), self.var_lang.get(), int(self.var_font.get())
        a.config_data.update({"theme": a.theme, "high_contrast": a.theme == "hc", "lang": a.lang, "font_size": a.font_size})
        a._save_config()
        a.apply_theme_and_fonts()
        self.destroy()


class TermsDialog(BaseDialog):
    def __init__(self, parent, app, read_only=False):
        super().__init__(parent, app, "terms_title", (740, 640), resizable=True)
        self.minsize(min(640, self._dw), min(540, self._dh))
        self.accepted, self.read_only = False, read_only
        P, t, fs = self.P, self.t, app.fs
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.title_label(t("terms_title"), 3).pack(pady=10, padx=20, anchor="w")
        bottom = tk.Frame(self, bg=P["bg_app"])
        bottom.pack(fill="x", side="bottom", padx=20, pady=12)
        frame = tk.Frame(self, bg=P["bg_card"], highlightbackground=P["border"], highlightthickness=1)
        frame.pack(fill="both", expand=True, padx=20, pady=6)
        txt = tk.Text(frame, wrap="word", font=(UI_FONT, max(9, fs - 1)), bg=P["bg_card"], fg=P["fg"],
                      padx=14, pady=10, relief="flat", highlightthickness=0)
        sb = ttk.Scrollbar(frame, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.insert("1.0", t("terms_body").strip())
        txt.config(state="disabled")
        if read_only:
            self.btn(bottom, t("btn_close"), self.destroy, "info").pack(side="right")
        else:
            self.var_check = tk.BooleanVar(value=False)
            tk.Checkbutton(bottom, text=t("terms_chk"), variable=self.var_check, command=self._toggle,
                           wraplength=680, justify="left", font=(UI_FONT, max(10, fs), "bold"), bg=P["bg_app"],
                           fg=P["fg"], selectcolor=P["bg_card"], activebackground=P["bg_app"],
                           activeforeground=P["fg"]).pack(anchor="w", pady=8)
            row = tk.Frame(bottom, bg=P["bg_app"])
            row.pack(fill="x")
            self.btn(row, t("btn_reject"), self._on_close, "danger").pack(side="left")
            self.btn_ok = self.btn(row, t("btn_accept"), self._on_accept, "ok")
            self.btn_ok.set_style(state="disabled")
            self.btn_ok.pack(side="right")
        self.make_modal()

    def _toggle(self):
        self.btn_ok.set_style(state="normal" if self.var_check.get() else "disabled")

    def _on_accept(self):
        self.accepted = True
        self.destroy()

    def _on_close(self):
        self.accepted = self.read_only
        self.destroy()


class ManualDialog(BaseDialog):
    """Manuale utente: indice a sinistra, testo scorrevole a destra (cambia con la lingua dell'app)."""

    def __init__(self, parent, app, section=0):
        super().__init__(parent, app, "manual_title", (980, 700), resizable=True)
        self.minsize(min(720, self._dw), min(460, self._dh))
        P, t, fs = self.P, self.t, app.fs
        self.title_label(t("manual_title"), 4).pack(pady=(10, 4), padx=20, anchor="w")
        bottom = tk.Frame(self, bg=P["bg_app"])
        bottom.pack(fill="x", side="bottom", padx=20, pady=10)
        self.btn(bottom, t("btn_close"), self.destroy, "neutral").pack(side="right")
        body = tk.Frame(self, bg=P["bg_app"])
        body.pack(fill="both", expand=True, padx=20, pady=6)

        side = tk.Frame(body, bg=P["bg_card"], highlightbackground=P["border"], highlightthickness=1)
        side.pack(side="left", fill="y", padx=(0, 10))
        self.lb = tk.Listbox(side, width=26, bd=0, highlightthickness=0, activestyle="none", exportselection=False,
                             bg=P["bg_card"], fg=P["fg"], selectbackground=P["accent"], selectforeground=P["on_accent"],
                             font=(UI_FONT, fs))
        self.lb.pack(fill="both", expand=True, padx=4, pady=4)

        frame = tk.Frame(body, bg=P["bg_card"], highlightbackground=P["border"], highlightthickness=1)
        frame.pack(side="left", fill="both", expand=True)
        self.txt = tk.Text(frame, wrap="word", bg=P["bg_card"], fg=P["fg"], relief="flat", highlightthickness=0,
                           padx=18, pady=12, font=(UI_FONT, fs), cursor="arrow", spacing2=2,
                           selectbackground=P["accent"], selectforeground=P["on_accent"])
        sb = ttk.Scrollbar(frame, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt.pack(side="left", fill="both", expand=True)

        tg = self.txt.tag_configure
        tg("h1", font=(UI_FONT, fs + 5, "bold"), foreground=P["accent"], spacing1=16, spacing3=6)
        tg("h2", font=(UI_FONT, fs + 1, "bold"), foreground=P["fg_muted"], spacing1=10, spacing3=3)
        tg("num", font=(UI_FONT, fs, "bold"), foreground=P["accent"])
        tg("step", lmargin1=14, lmargin2=36, spacing1=3)
        tg("bullet", lmargin1=16, lmargin2=34, spacing1=2)
        tg("tip", lmargin1=12, lmargin2=12, spacing1=8, spacing3=8, background=P["bg_sub"], foreground=P["fg"],
           font=(UI_FONT, fs, "italic"))
        tg("para", spacing1=4)
        tg("link", foreground=P["accent"], underline=True)
        self.txt.tag_bind("link", "<Enter>", lambda e: self.txt.config(cursor="hand2"))
        self.txt.tag_bind("link", "<Leave>", lambda e: self.txt.config(cursor="arrow"))
        self.txt.tag_bind("link", "<Button-1>", self._open_link)

        for i, (title, lines) in enumerate(MANUAL.get(app.lang, MANUAL["it"])):
            self.txt.mark_set(f"sec{i}", "end-1c")
            self.txt.mark_gravity(f"sec{i}", "left")
            self.lb.insert(tk.END, "  " + title)
            self._ins(title + "\n", "h1")
            for ln in lines:
                m = re.match(r"(\d+\.)\s+(.*)", ln)
                if ln.startswith("## "):
                    self._ins(ln[3:] + "\n", "h2")
                elif ln.startswith("! "):
                    self._ins("💡 " + ln[2:] + "\n", "tip")
                elif ln.startswith("• "):
                    self._ins(ln + "\n", "bullet")
                elif m:
                    self._ins(m.group(1) + "  ", "num", "step")
                    self._ins(m.group(2) + "\n", "step")
                else:
                    self._ins(ln + "\n", "para")
        self.txt.config(state="disabled")
        self.lb.bind("<<ListboxSelect>>", self._jump)
        self.bind("<Escape>", lambda e: self.destroy())
        section = max(0, min(section, self.lb.size() - 1))
        self.lb.selection_set(section)
        self.after(50, lambda: self.txt.yview(f"sec{section}"))
        self.make_modal()

    def _ins(self, text, *tags):
        """Inserisce testo trasformando gli indirizzi web in link cliccabili."""
        for part in re.split(r"(https?://[^\s)]+)", text):
            if part:
                self.txt.insert(tk.END, part, tags + (("link",) if part.startswith("http") else ()))

    def _open_link(self, event):
        idx = self.txt.index(f"@{event.x},{event.y}")
        rng = self.txt.tag_prevrange("link", f"{idx}+1c")
        if rng:
            webbrowser.open(self.txt.get(*rng))

    def _jump(self, _e=None):
        sel = self.lb.curselection()
        if sel:
            self.txt.yview(f"sec{sel[0]}")


class SupportDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, app, "support_title", (560, 540))
        P, t = self.P, self.t
        self.title_label(f"{APP_NAME} (v{APP_VERSION})", 5).pack(pady=12)
        card = tk.Frame(self, bg=P["bg_card"], highlightbackground=P["border"], highlightthickness=1, padx=18, pady=14)
        card.pack(fill="both", expand=True, padx=20, pady=6)
        tk.Label(card, text=t("support_text"), font=(UI_FONT, app.fs), bg=P["bg_card"], fg=P["fg"],
                 justify="left").pack(anchor="w", pady=8)
        tk.Label(card, text=t("support_lic"), font=(UI_FONT, max(9, app.fs - 1), "italic"), bg=P["bg_card"], fg=P["fg"],
                 wraplength=int(480 * app.sc), justify="left").pack(anchor="w", pady=(0, 8))
        for key, url, variant in [
            ("support_site", URL_SITO, "info"), ("support_paypal", URL_PAYPAL, "info"),
            ("support_kofi", URL_KOFI, "ok"),
            ("support_src", URL_REPO, "neutral"), ("support_mail", URL_ISSUES, "neutral"),
        ]:
            self.btn(card, t(key), lambda u=url: webbrowser.open(u), variant,
                     on=P["bg_card"]).pack(fill="x", pady=4)
        self.btn(self, t("btn_close"), self.destroy, "neutral").pack(side="bottom", pady=10, before=card)
        self.make_modal()


# ============================================================================
# ICONA, AREA SCORREVOLE E SCHERMATA DI AVVIO
# ============================================================================
_ICON_REFS = []
_UI_FONT_DONE = False


def pick_ui_font(root):
    global UI_FONT, _UI_FONT_DONE
    if not _UI_FONT_DONE:
        fams = set(tkfont.families(root))
        UI_FONT = next((f for f in ("Segoe UI", "Helvetica Neue", "Ubuntu", "DejaVu Sans", "Arial") if f in fams),
                       tkfont.nametofont("TkDefaultFont").actual("family"))
        _UI_FONT_DONE = True
    return UI_FONT


def find_icon_path():
    p = resource_path("icona.ico")
    return p if os.path.exists(p) else None


def find_splash_logo():
    p = resource_path("splash_logo.png")
    return p if os.path.exists(p) else None


def load_icon_image(path, size=128):
    """Legge il .ico (prende la risoluzione più alta contenuta) e lo ridimensiona."""
    from PIL import Image as _I
    im = _I.open(path)
    try:
        sizes = sorted(im.info.get("sizes") or [])
        if sizes:
            im.size = sizes[-1]
    except Exception:  # noqa: BLE001
        pass
    im.load()
    img = im.convert("RGBA")
    img.thumbnail((size, size), _I.Resampling.LANCZOS)
    return img


def apply_app_icon(root):
    """Imposta l'icona del programma come predefinita per TUTTE le finestre (anche dialoghi e finestre future)."""
    path = find_icon_path()
    if not path:
        return
    try:
        root.iconbitmap(default=path)          # Windows: .ico multi-risoluzione
        return
    except tk.TclError:
        pass
    if ImageTk is not None:                    # macOS/Linux: icona da immagine
        try:
            ph = ImageTk.PhotoImage(load_icon_image(path, 64))
            root.iconphoto(True, ph)
            _ICON_REFS.append(ph)
        except Exception:  # noqa: BLE001
            pass


def quick_lang():
    try:
        with open(get_config_path(), "r", encoding="utf-8") as f:
            lang = json.load(f).get("lang", "it")
    except Exception:  # noqa: BLE001
        lang = "it"
    return lang if lang in ("it", "en") else "it"


def _fix_std_streams():
    """In un EXE senza console stdout/stderr sono None: alcune librerie (tqdm, logging) andrebbero in errore."""
    for name in ("stdout", "stderr"):
        if getattr(sys, name, None) is None:
            setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))
    if getattr(sys, "stdin", None) is None:
        sys.stdin = open(os.devnull, "r", encoding="utf-8")


class ScrollFrame(tk.Frame):
    """Contenitore che mostra le barre di scorrimento SOLO quando il contenuto non entra nella finestra:
    a qualsiasi risoluzione nessun pulsante o campo va perso."""
    SB = 16

    def __init__(self, parent):
        super().__init__(parent, bd=0, highlightthickness=0)
        self.canvas = tk.Canvas(self, bd=0, highlightthickness=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.hsb = ttk.Scrollbar(self, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)
        self.inner = tk.Frame(self.canvas, bd=0, highlightthickness=0)
        self._win = self.canvas.create_window(0, 0, window=self.inner, anchor="nw")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.hsb.grid(row=1, column=0, sticky="ew")
        self.vsb_on = self.hsb_on = False
        self.bind("<Configure>", lambda e: self.fit())
        self.inner.bind("<Configure>", lambda e: self.after_idle(self.fit))

    def fit(self):
        W, H = self.winfo_width(), self.winfo_height()
        if W < 30 or H < 30:
            return
        rw, rh = self.inner.winfo_reqwidth(), self.inner.winfo_reqheight()
        sb = self.SB
        need_h = rw > W
        need_v = rh > H - (sb if need_h else 0)
        need_h = rw > W - (sb if need_v else 0)
        (self.vsb.grid if need_v else self.vsb.grid_remove)()
        (self.hsb.grid if need_h else self.hsb.grid_remove)()
        cw, ch = W - (sb if need_v else 0), H - (sb if need_h else 0)
        w, h = max(cw, rw), max(ch, rh)
        self.canvas.itemconfigure(self._win, width=w, height=h)
        self.canvas.configure(scrollregion=(0, 0, w, h))
        self.vsb_on, self.hsb_on = need_v, need_h
        if not need_v:
            self.canvas.yview_moveto(0)
        if not need_h:
            self.canvas.xview_moveto(0)


SPLASH_TXT = {
    "it": {"tag": "Gestione PDF 100% in locale", "start": "Avvio in corso…", "libs": "Caricamento del motore PDF…",
           "ocr": "Preparazione degli strumenti OCR…", "ui": "Costruzione dell'interfaccia…", "ready": "Pronto!"},
    "en": {"tag": "100% local PDF toolkit", "start": "Starting…", "libs": "Loading the PDF engine…",
           "ocr": "Preparing OCR tools…", "ui": "Building the interface…", "ready": "Ready!"},
}


class SplashScreen(tk.Toplevel):
    """Schermata di avvio: compare subito, mentre le librerie pesanti vengono caricate in background."""
    BG, ACC, MUTED = "#0f2942", "#38bdf8", "#9fb3c8"

    def __init__(self, root, lang="it"):
        super().__init__(root)
        self.txt = SPLASH_TXT.get(lang, SPLASH_TXT["it"])
        self.overrideredirect(True)
        self.configure(bg=self.BG)
        try:
            self.attributes("-topmost", True)
            self.attributes("-alpha", 0.0)
        except tk.TclError:
            pass
        try:
            s = max(1.0, min(2.5, root.winfo_fpixels("1i") / 96.0))
        except tk.TclError:
            s = 1.0
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.logo_mode = find_splash_logo() is not None
        W, H = min(int(520 * s), sw - 20), min(int((380 if self.logo_mode else 340) * s), sh - 20)
        self.geometry(f"{W}x{H}+{(sw - W) // 2}+{max(0, (sh - H) // 3)}")
        self.W, self.H, self.icon_px = W, H, int((210 if self.logo_mode else 112) * s)
        self.pil_icon, self._photo, self._img_id, self._alpha = None, None, None, 0.0
        self.light = False   # True: ridisegna soltanto, senza eseguire i timer/eventi della finestra principale
        self.value, self.target, self.status = 0.0, 0.04, self.txt["start"]
        F, cx = UI_FONT, W // 2
        c = self.canvas = tk.Canvas(self, width=W, height=H, bg=self.BG, highlightthickness=0, bd=0)
        c.pack(fill="both", expand=True)
        c.create_rectangle(1, 1, W - 2, H - 2, outline=self.ACC, width=2)
        c.create_rectangle(0, 0, W, int(5 * s), fill=self.ACC, width=0)
        lg = self.logo_mode
        self._cy, r = int((128 if lg else 112) * s), int(56 * s)
        self._ph = [c.create_oval(cx - r, self._cy - r, cx + r, self._cy + r, fill="#16385c", outline=self.ACC, width=2),
                    c.create_text(cx, self._cy, text="PDF", fill=self.ACC, font=(F, 26, "bold"))]
        if not lg:   # senza logo: titolo scritto; con il logo il nome è già nell'immagine
            c.create_text(cx, int(208 * s), text=APP_NAME, fill="#ffffff", font=(F, 22, "bold"))
        c.create_text(cx, int((258 if lg else 238) * s), text=self.txt["tag"], fill=self.MUTED, font=(F, 11 if lg else 10))
        by = int((294 if lg else 272) * s)
        self.x0, self.x1, self.y0, self.y1 = int(60 * s), W - int(60 * s), by, by + int(6 * s)
        c.create_rectangle(self.x0, self.y0, self.x1, self.y1, fill="#1e3a5f", width=0)
        self.bar = c.create_rectangle(self.x0, self.y0, self.x0, self.y1, fill=self.ACC, width=0)
        self.status_id = c.create_text(cx, by + int(26 * s), text=self.status, fill="#cbd5e1", font=(F, 9))
        link = c.create_text(cx, H - int(24 * s), text=URL_SITO.replace("https://", ""), fill=self.ACC,
                             font=(F, 10, "underline"))
        c.tag_bind(link, "<Button-1>", lambda e: webbrowser.open(URL_SITO))
        c.create_text(int(16 * s), H - int(24 * s), text=f"v{APP_VERSION}", fill=self.MUTED, font=(F, 9), anchor="w")

    def set(self, status=None, pct=None):
        """Sicura da chiamare anche da un thread: aggiorna solo valori, il disegno lo fa pump()."""
        if status:
            self.status = status
        if pct is not None:
            self.target = max(self.target, min(1.0, pct / 100.0))

    def pump(self):
        try:
            if self.value < self.target:
                self.value = min(self.target, self.value + max(0.004, (self.target - self.value) * 0.2))
            self.canvas.coords(self.bar, self.x0, self.y0, self.x0 + (self.x1 - self.x0) * self.value, self.y1)
            self.canvas.itemconfigure(self.status_id, text=self.status)
            if self._alpha < 1.0:                                   # dissolvenza in entrata
                self._alpha = min(1.0, self._alpha + 0.15)
                try:
                    self.attributes("-alpha", self._alpha)
                except tk.TclError:
                    pass
            if self.pil_icon is not None and self._img_id is None and ImageTk is not None:
                self._photo = ImageTk.PhotoImage(self.pil_icon)
                for item in self._ph:
                    self.canvas.delete(item)
                self._img_id = self.canvas.create_image(self.W // 2, self._cy, image=self._photo)
            if self.light:
                self.update_idletasks()
            else:
                self.update()
        except tk.TclError:
            pass

    def finish(self):
        for _ in range(60):
            if self.value >= 0.999:
                break
            self.pump()
            time.sleep(0.008)
        self.pump()


# ============================================================================
# APPLICAZIONE
# ============================================================================
class FDCPDFUtilityApp:
    def __init__(self, root, splash=None):
        self.root = root
        self._splash_obj = splash
        load_libraries()  # nessun effetto se già caricate (avvio normale); utile nei test
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        # finestra che si adatta a QUALSIASI schermo: mai più grande dello schermo, minimo ridotto (il resto scorre)
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        w, h = min(1280, int(sw * 0.96)), min(860, int(sh * 0.90))
        self.root.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        self.root.minsize(min(760, sw - 40), min(520, sh - 120))
        pick_ui_font(self.root)
        try:
            self.sc = max(1.0, min(2.5, self.root.winfo_fpixels("1i") / 96.0))
        except tk.TclError:
            self.sc = 1.0

        self.tesseract_ok = configure_tesseract_path()
        apply_app_icon(self.root)

        self.config_path = get_config_path()
        self.config_data = self._load_config()
        try:
            self.font_size = max(9, min(15, int(self.config_data.get("font_size", 11))))
        except (TypeError, ValueError):
            self.font_size = 11
        self.theme = self.config_data.get("theme", "hc" if self.config_data.get("high_contrast") else "light")
        if self.theme not in THEMES:
            self.theme = "light"
        self.lang = self.config_data.get("lang", "it")
        if self.lang not in TRANSLATIONS:
            self.lang = "it"
        self.pal, self.fs = THEMES[self.theme], self.font_size

        # --- stato ---
        self._themed, self.open_btns, self.panes, self._balanced = [], {}, [], set()
        self.last = {}                 # ultimi file generati per ogni funzione
        self._pwds, self._pagecount = {}, {}   # password PDF inserite / pagine per file
        self._busy, self._toast_job = False, None
        self._q = queue.Queue()
        self._tab_cfg, self._hdr_wide = None, None
        self._compact, self._cfg_job, self.scrollframes, self._argos = False, None, [], None
        self._argos_cache, self._argos_index = {}, False
        self.lista_percorsi, self.rotazioni, self.img_anteprima, self._info1 = [], {}, None, None
        self.split_pdf_path, self.split_page_count, self.split_current_page, self.img_split_anteprima = None, 0, 0, None
        self.comp_pdf_path, self.comp_n_pages, self.comp_orig_size, self.comp_stats = None, 0, 0, None
        self.pdf2img_path, self.pdf2img_pages, self.img2pdf_files = None, 0, []
        self.sec_pdf_path, self.sec_protected = None, False
        self.ocr_source_path, self.num_pdf_path, self.num_page_count = None, None, 0
        self.detected_lang_code = None

        self.root.report_callback_exception = self._on_tk_error
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.style = ttk.Style()
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass

        self._splash_step("ui", 72)
        self.setup_ui()
        self._splash_step("ui", 90)
        self.apply_theme_and_fonts()
        self._splash_step("ready", 97)
        self.root.after(40, self._poll)
        self.root.after(150, self._balance_split_panes)
        self.notebook.bind("<<NotebookTabChanged>>", lambda e: self.root.after(60, self._balance_split_panes))
        self.notebook.bind("<Configure>", lambda e: self._fit_tabs())
        self.root.bind("<F1>", lambda e: self.apri_manuale())
        self.root.bind("<Configure>", self._on_root_cfg)
        self.root.bind_all("<MouseWheel>", self._on_wheel)
        self.root.bind_all("<Button-4>", self._on_wheel)
        self.root.bind_all("<Button-5>", self._on_wheel)
        if not self.config_data.get("terms_accepted", False) or self.config_data.get("terms_version") != TERMS_VERSION:
            self.root.after(250, self._check_terms_startup)

    # ------------------------------------------------------------------ base
    def _splash_step(self, key, pct):
        sp = self._splash_obj
        if sp is not None:
            sp.set(sp.txt.get(key, key), pct)
            sp.pump()

    def show(self):
        """Mostra la finestra principale (era nascosta durante il caricamento) a schermo intero."""
        self.root.deiconify()
        self._maximize_window()
        self.root.lift()
        self.root.focus_force()

    def _on_root_cfg(self, e):
        if e.widget is not self.root:
            return
        if self._cfg_job:
            self.root.after_cancel(self._cfg_job)
        self._cfg_job = self.root.after(120, self._compact_check)

    def _compact_check(self):
        """Con finestre basse nasconde il sottotitolo per lasciare più spazio al contenuto."""
        compact = self.root.winfo_height() < 700
        if compact != self._compact:
            self._compact = compact
            if compact:
                self.lbl_app_sub.pack_forget()
            else:
                self.lbl_app_sub.pack(anchor="w")

    def _on_wheel(self, e):
        w = e.widget
        if not isinstance(w, tk.Misc):
            return
        cls = w.winfo_class()
        if isinstance(w, (tk.Text, tk.Listbox)) or cls in ("TCombobox", "Listbox", "Text", "TScrollbar"):
            return      # questi widget scorrono da soli
        while w is not None and not isinstance(w, ScrollFrame):
            w = getattr(w, "master", None)
        if w is not None and w.vsb_on:
            delta = -1 if (getattr(e, "num", 0) == 4 or getattr(e, "delta", 0) > 0) else 1
            w.canvas.yview_scroll(delta * 2, "units")

    def _maximize_window(self):
        try:
            self.root.state("zoomed")
        except tk.TclError:
            try:
                self.root.attributes("-zoomed", True)
            except tk.TclError:
                w, h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
                self.root.geometry(f"{w}x{h}+0+0")

    def _tr(self, key, **kw):
        txt = TRANSLATIONS.get(self.lang, TRANSLATIONS["it"]).get(key) or TRANSLATIONS["it"].get(key, key)
        return txt.format(**kw) if kw else txt

    def _load_config(self):
        default = {"terms_accepted": False, "font_size": 11, "theme": "light", "high_contrast": False, "lang": "it"}
        try:
            with open(self.config_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                default.update(data)
        except (OSError, ValueError):
            pass
        return default

    def _save_config(self):
        try:
            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(self.config_data, f, indent=2)
        except OSError:
            log.warning("Impossibile salvare la configurazione")

    def _check_terms_startup(self):
        dlg = TermsDialog(self.root, self, read_only=False)
        self.root.wait_window(dlg)
        if dlg.accepted:
            self.config_data["terms_accepted"] = True
            self.config_data["terms_version"] = TERMS_VERSION
            self._save_config()
        else:
            self.root.destroy()

    def _on_tk_error(self, exc, val, tb):
        import traceback
        log.error("Errore non gestito:\n%s", "".join(traceback.format_exception(exc, val, tb)))
        try:
            messagebox.showerror(self._tr("d_error"), f"{val}")
        except tk.TclError:
            pass

    def _on_close(self):
        if self._busy and not messagebox.askyesno(self._tr("d_confirm"), self._tr("m_quit_busy")):
            return
        self.root.destroy()

    # ---------------------------------------------------------- widget factory
    def _reg(self, w, role, **o):
        self._themed.append((w, role, o))
        return w

    def make_button(self, parent, text, cmd, variant="primary", parent_bg="#ffffff", height=36, big=False):
        b = RoundedButton(parent, text=text, command=cmd, height=int(height * self.sc), parent_bg=parent_bg,
                          font=(UI_FONT, self.fs + 1 if big else max(9, self.fs - 1), "bold"))
        b.set_style(colors=self._variant_colors(variant))
        return b

    def _variant_colors(self, v):
        P = self.pal
        table = {
            "primary": (P["accent"], P["on_accent"]), "info": ("#075985" if P["hc"] else "#0369a1", "#ffffff"),
            "ok": ("#0f766e" if P["hc"] else "#0d9488", "#ffffff"), "danger": ("#dc2626", "#ffffff"),
            "neutral": (P["neutral_bg"], P["neutral_fg"]), "header": (P["btn_header"], "#ffffff"),
            "warn": ("#b45309", "#ffffff"),
        }
        bg, fg = table.get(v, table["primary"])
        border = P["border"] if v == "neutral" else (P["accent"] if P["hc"] else None)
        return dict(bg=bg, fg=fg, border=border, focus=P["warn"])

    def _frame(self, p, role="frame", **kw):
        return self._reg(tk.Frame(p, **kw), role)

    def _lbl(self, p, role="lbl", tkey=None, **kw):
        return self._reg(tk.Label(p, **kw), role, tkey=tkey)

    def _btn(self, p, tkey, cmd, variant="primary", on="card", h=36, big=False, small=False):
        b = RoundedButton(p, command=cmd, height=int(h * self.sc), padx=9 if small else 16)
        return self._reg(b, "btn", tkey=tkey, variant=variant, on=on, big=big, small=small)

    def _radio(self, p, tkey, var, val, cmd=None, text=None, on="card"):
        w = tk.Radiobutton(p, variable=var, value=val, command=cmd, anchor="w")
        return self._reg(w, "radio_" + on, tkey=tkey, text=text)

    def _check(self, p, tkey, var, cmd=None, on="card"):
        return self._reg(tk.Checkbutton(p, variable=var, command=cmd, anchor="w"), "check_" + on, tkey=tkey)

    def _entry(self, p, **kw):
        return self._reg(tk.Entry(p, **kw), "entry")

    def _text(self, p, **kw):
        return self._reg(scrolledtext.ScrolledText(p, wrap="word", bd=0, **kw), "text")

    def _list(self, p):
        return self._reg(tk.Listbox(p, selectmode="single", activestyle="none", bd=0, highlightthickness=0,
                                    exportselection=False), "list")

    def _paned(self, parent, ratio=0.5):
        pw = tk.PanedWindow(parent, orient="horizontal", sashwidth=8, sashrelief="flat", bd=0)
        self._reg(pw, "paned")
        self.panes.append((pw, ratio))
        pw.pack(fill="both", expand=True, padx=12, pady=8)
        return pw

    def _open_btn(self, p, tkey, key, on="card", h=36):
        b = self._btn(p, tkey, lambda k=key: self._open_last(k), "info", on=on, h=h)
        b.set_style(state="disabled")
        self.open_btns[key] = b
        return b

    def _file_row(self, p, tkey, cmd):
        row = self._frame(p, "frame")
        row.pack(fill="x", pady=8)
        b = self._btn(row, tkey, cmd)
        b.pack(side="left")
        lbl = self._lbl(row, "lblb", anchor="w", padx=12)
        lbl.pack(side="left", fill="x", expand=True)
        return b, lbl

    def _action_bar(self, parent, tkey, cmd, clear_cmd, on="app", h=44, big=True, padx=12, pady=8):
        bar = self._frame(parent, "frame_" + on)
        bar.pack(fill="x", side="bottom", padx=padx, pady=pady)
        self._btn(bar, "btn_clear", clear_cmd, "neutral", on=on, h=h).pack(side="left", padx=(0, 8))
        main = self._btn(bar, tkey, cmd, "primary", on=on, h=h, big=big)
        main.pack(side="left", fill="x", expand=True)
        return main

    def _bind_resize(self, holder, callback):
        job = {"id": None}

        def on_cfg(_e):
            if job["id"]:
                self.root.after_cancel(job["id"])
            job["id"] = self.root.after(180, callback)
        holder.bind("<Configure>", on_cfg)

    def _text_toolbar(self, parent, widget, paste=False, save=True, on="card"):
        row = self._frame(parent, "frame_" + on)
        row.pack(fill="x", pady=(0, 4))
        if paste:
            self._btn(row, "btn_paste", lambda: self._paste_into(widget), "neutral", on=on, h=30).pack(side="left", padx=2)
        else:
            self._btn(row, "btn_copy", lambda: self._copy_text(widget), "neutral", on=on, h=30).pack(side="left", padx=2)
        self._btn(row, "btn_clear_text", lambda: self._clear_text(widget), "neutral", on=on, h=30).pack(side="left", padx=2)
        if save:
            self._btn(row, "btn_save_txt", lambda: self._save_txt(widget), "neutral", on=on, h=30).pack(side="left", padx=2)
        return row

    # ------------------------------------------------------------------- UI
    def setup_ui(self):
        # footer + stato
        self.footer_frame = self._frame(self.root, "frame_sub", padx=20, pady=8)
        self.footer_frame.pack(fill="x", side="bottom")
        self.lbl_footer = self._reg(tk.Label(self.footer_frame), "footer")
        self.lbl_footer.pack(side="left")
        self.lbl_link = self._reg(tk.Label(self.footer_frame, text="fdcsviluppo.github.io", cursor="hand2"), "footerlink")
        self.lbl_link.pack(side="right")
        self.lbl_link.bind("<Button-1>", lambda e: webbrowser.open(URL_SITO))
        self.progress_frame = self._frame(self.root, "frame_app", padx=20, pady=4)
        self.progress_frame.pack(fill="x", side="bottom")
        self.lbl_stato = self._reg(tk.Label(self.progress_frame, anchor="w"), "status")
        self.lbl_stato.pack(fill="x")
        self.progress = ttk.Progressbar(self.progress_frame, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", pady=4)

        # header (griglia: i pulsanti vanno su una seconda riga se la finestra è stretta)
        self.header_frame = self._frame(self.root, "frame_hdr", padx=20, pady=8)
        self.header_frame.pack(fill="x", side="top")
        self.header_frame.grid_columnconfigure(0, weight=1)
        self.title_box = self._frame(self.header_frame, "frame_hdr")
        self.title_box.grid(row=0, column=0, sticky="w")
        self.lbl_app_title = self._reg(tk.Label(self.title_box, text=APP_NAME), "title")
        self.lbl_app_title.pack(anchor="w")
        self.lbl_app_sub = self._reg(tk.Label(self.title_box), "subtitle")
        self.lbl_app_sub.pack(anchor="w")
        self.tools_box = self._frame(self.header_frame, "frame_hdr")
        self.tools_box.grid(row=0, column=1, sticky="e")
        for tkey, cmd, var in [("btn_clear_all", self.pulisci_tutto, "warn"), ("btn_manual", self.apri_manuale, "info"),
                               ("btn_settings", self.apri_impostazioni, "header"), ("btn_privacy", self.apri_termini, "header"),
                               ("btn_support", self.apri_supporto, "ok")]:
            self._btn(self.tools_box, tkey, cmd, var, on="hdr", h=30, small=True).pack(side="left", padx=3)
        self.header_frame.bind("<Configure>", self._layout_header)

        # toast (notifica non bloccante)
        self.toast = tk.Label(self.root, padx=18, pady=10)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=20, pady=8)
        builders = [self._build_tab_unisci_word, self._build_tab_pagine, self._build_tab_comprimi, self._build_tab_immagini,
                    self._build_tab_sicurezza, self._build_tab_ocr_num, self._build_tab_traduttore]
        for build in builders:
            sf = ScrollFrame(self.notebook)
            self._reg(sf, "scroll")
            self.scrollframes.append(sf)
            self.notebook.add(sf, text="")
            build(sf.inner)

    # ---- scheda 1
    def _build_tab_unisci_word(self, p):
        self.btn_unisci = self._action_bar(p, "btn_merge_all", self.unisci, self.pulisci_scheda1)
        bar = self._frame(p, "frame_app")
        bar.pack(fill="x", side="bottom", padx=12, pady=2)
        self.btn_word = self._btn(bar, "btn_to_word", self.converti_in_word, "ok", on="app", h=34)
        self.btn_word.pack(side="left", padx=3)
        self._open_btn(bar, "btn_open_pdf", "merge", on="app", h=34).pack(side="left", padx=3)
        self._open_btn(bar, "btn_open_docx", "docx", on="app", h=34).pack(side="left", padx=3)
        self.lbl_totale_pagine = self._lbl(bar, "muted_app")
        self.lbl_totale_pagine.pack(side="right", padx=10)

        self.paned = self._paned(p, 0.56)
        left = self._frame(self.paned, "frameb")
        self.paned.add(left, minsize=320, stretch="always")
        self._lbl(left, "hdr", "list_header", anchor="w", padx=12, pady=8).pack(fill="x")
        row = self._frame(left, "frame")
        row.pack(fill="x", side="bottom", padx=8, pady=8)
        for tkey, cmd, var in [("btn_add_pdf", self.aggiungi, "primary"), ("btn_remove", self.rimuovi, "danger"),
                               ("btn_up", self.muovi_su, "neutral"), ("btn_down", self.muovi_giu, "neutral"),
                               ("btn_clear_list", self.svuota_lista, "neutral")]:
            self._btn(row, tkey, cmd, var, h=34).pack(side="left", padx=3)
        inner = self._frame(left, "frame")
        inner.pack(fill="both", expand=True, padx=6, pady=6)
        self.lb_files = self._list(inner)
        sb = ttk.Scrollbar(inner, command=self.lb_files.yview)
        self.lb_files.config(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.lb_files.pack(side="left", fill="both", expand=True)
        self.lb_files.bind("<<ListboxSelect>>", self.mostra_anteprima)
        self.lb_files.bind("<Button-3>", self.mostra_menu_contestuale)
        self.lb_files.bind("<Delete>", lambda e: self.rimuovi())

        right = self._frame(self.paned, "frameb")
        self.paned.add(right, minsize=300, stretch="always")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)
        self._lbl(right, "hdr", "prev_header", anchor="w", padx=12, pady=8).grid(row=0, column=0, sticky="ew")
        self.preview_holder = self._frame(right, "frame")
        self.preview_holder.grid(row=1, column=0, sticky="nsew", padx=10, pady=8)
        self.preview_holder.pack_propagate(False)
        self.preview_holder.configure(width=int(220 * self.sc), height=int(240 * self.sc))
        self.lbl_img = self._lbl(self.preview_holder, "lbl")
        self.lbl_img.pack(fill="both", expand=True)
        self._bind_resize(self.preview_holder, self.mostra_anteprima)
        rot = self._frame(right, "frame")
        rot.grid(row=2, column=0, sticky="ew", pady=6)
        self._btn(rot, "btn_rotate", self.ruota_file, "info", h=34).pack()
        self.lbl_pagine_singolo = self._lbl(right, "hdr", pady=8)
        self.lbl_pagine_singolo.grid(row=3, column=0, sticky="ew")

    # ---- scheda 2
    def _build_tab_pagine(self, p):
        self.btn_esegui_split = self._action_bar(p, "btn_exec_split", self.esegui_operazione_pagine, self.pulisci_scheda2)
        self.paned_split = self._paned(p, 0.56)
        left = self._frame(self.paned_split, "frameb")
        self.paned_split.add(left, minsize=360, stretch="always")
        self._lbl(left, "hdr", "split_1", anchor="w", padx=12, pady=8).pack(fill="x")
        frow = self._frame(left, "frame", padx=14, pady=10)
        frow.pack(fill="x")
        self._btn(frow, "btn_choose_pdf", self.scegli_pdf_pagine).pack(side="left")
        self.lbl_split_file_info = self._lbl(frow, "lblb", anchor="w", padx=12)
        self.lbl_split_file_info.pack(side="left", fill="x", expand=True)
        self._lbl(left, "hdr", "split_2", anchor="w", padx=12, pady=8).pack(fill="x")
        box = self._frame(left, "frame", padx=16, pady=10)
        box.pack(fill="both", expand=True)
        self.var_split_mode = tk.StringVar(value="estrai")
        for tkey, val in [("rb_extract", "estrai"), ("rb_delete", "elimina"), ("rb_single", "singole")]:
            self._radio(box, tkey, self.var_split_mode, val, self._aggiorna_stato_campo_pagine).pack(fill="x", pady=4)
        rng = self._frame(box, "frame", pady=10)
        rng.pack(fill="x")
        self._lbl(rng, "lblb", "lbl_range", anchor="w").pack(fill="x", pady=2)
        self.entry_range = self._entry(rng)
        self.entry_range.pack(fill="x", ipady=5)
        self._lbl(rng, "muted", "lbl_range_hint", anchor="w").pack(fill="x", pady=3)
        self._open_btn(box, "btn_open_split", "split").pack(fill="x", pady=8)

        right = self._frame(self.paned_split, "frameb")
        self.paned_split.add(right, minsize=300, stretch="always")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)
        self._lbl(right, "hdr", "split_prev_hdr", anchor="w", padx=12, pady=8).grid(row=0, column=0, sticky="ew")
        self.split_prev_holder = self._frame(right, "frame")
        self.split_prev_holder.grid(row=1, column=0, sticky="nsew", padx=10, pady=8)
        self.split_prev_holder.pack_propagate(False)
        self.split_prev_holder.configure(width=int(220 * self.sc), height=int(240 * self.sc))
        self.lbl_split_img = self._lbl(self.split_prev_holder, "lbl")
        self.lbl_split_img.pack(fill="both", expand=True)
        self._bind_resize(self.split_prev_holder, self._render_split_preview)
        nav = self._frame(right, "frame")
        nav.grid(row=2, column=0, sticky="ew", pady=6)
        self.btn_prev_page = self._btn(nav, "btn_prev", self.pagina_precedente_split, "neutral", h=34)
        self.btn_prev_page.pack(side="left", padx=14)
        self.btn_next_page = self._btn(nav, "btn_next", self.pagina_successiva_split, "neutral", h=34)
        self.btn_next_page.pack(side="right", padx=14)
        self.btn_prev_page.set_style(state="disabled")
        self.btn_next_page.set_style(state="disabled")
        self.lbl_split_page_counter = self._lbl(right, "hdr", pady=8)
        self.lbl_split_page_counter.grid(row=3, column=0, sticky="ew")

    # ---- scheda 3
    def _build_tab_comprimi(self, p):
        self.btn_comprimi = self._action_bar(p, "btn_compress", self.comprimi_pdf, self.pulisci_scheda3)
        card = self._frame(p, "frameb", padx=20, pady=14)
        card.pack(fill="both", expand=True, side="top", padx=12, pady=6)
        self._lbl(card, "hdr", "comp_1", anchor="w", padx=12, pady=8).pack(fill="x")
        _, self.lbl_comp_file_info = self._file_row(card, "btn_choose_pdf", self.scegli_pdf_compressione)
        self._lbl(card, "hdr", "comp_2", anchor="w", padx=12, pady=8).pack(fill="x", pady=6)
        box = self._frame(card, "frame", pady=10, padx=10)
        box.pack(fill="x")
        self.var_comp_level = tk.StringVar(value="media")
        for tkey, val in [("comp_light", "leggera"), ("comp_med", "media"), ("comp_high", "alta")]:
            self._radio(box, tkey, self.var_comp_level, val).pack(fill="x", pady=4)
        sbox = self._frame(card, "frameb_sub", padx=16, pady=10)
        sbox.pack(fill="x", pady=8)
        self.lbl_comp_stats = self._lbl(sbox, "lblb_sub", anchor="w")
        self.lbl_comp_stats.pack(fill="x")
        self._open_btn(card, "btn_open_comp", "comp").pack(fill="x", pady=6)

    # ---- scheda 4
    def _build_tab_immagini(self, p):
        self.paned_img = self._paned(p, 0.5)
        # PDF -> immagini
        a = self._frame(self.paned_img, "frameb", padx=16, pady=14)
        self.paned_img.add(a, minsize=380, stretch="always")
        self._lbl(a, "hdr", "p2i_hdr", anchor="w", padx=12, pady=8).pack(fill="x")
        self._action_bar(a, "btn_exp_img", self.esporta_pdf_in_immagini, self.pulisci_p2i, on="card", h=40, big=False, padx=0, pady=6)
        self._open_btn(a, "btn_open_img_dir", "imgdir").pack(side="bottom", fill="x")
        _, self.lbl_p2i_info = self._file_row(a, "btn_choose_pdf", self.scegli_pdf_per_immagini)
        r1 = self._frame(a, "frame", pady=6)
        r1.pack(fill="x")
        self._lbl(r1, "lblb", "lbl_fmt").pack(side="left")
        self.var_img_fmt = tk.StringVar(value="PNG")
        for f in ("PNG", "JPG"):
            self._radio(r1, None, self.var_img_fmt, f, text=f).pack(side="left", padx=10)
        r2 = self._frame(a, "frame", pady=6)
        r2.pack(fill="x")
        self._lbl(r2, "lblb", "lbl_dpi").pack(side="left")
        self.var_img_dpi = tk.StringVar(value="150")
        for d in ("100", "150", "200", "300"):
            self._radio(r2, None, self.var_img_dpi, d, text=f"{d} DPI").pack(side="left", padx=6)
        r3 = self._frame(a, "frame", pady=6)
        r3.pack(fill="x")
        self._lbl(r3, "lblb", "lbl_p2i_pages", anchor="w").pack(anchor="w")
        self.var_p2i_mode = tk.StringVar(value="all")
        self._radio(r3, "rb_p2i_all", self.var_p2i_mode, "all", self._aggiorna_stato_p2i_pagine).pack(fill="x", pady=2)
        r4 = self._frame(r3, "frame")
        r4.pack(fill="x", pady=3)
        self._radio(r4, "rb_p2i_sel", self.var_p2i_mode, "selected", self._aggiorna_stato_p2i_pagine).pack(side="left")
        self.entry_p2i_range = self._entry(r4, width=18, state="disabled")
        self.entry_p2i_range.pack(side="left", padx=8, ipady=3)

        # immagini -> PDF
        b = self._frame(self.paned_img, "frameb", padx=16, pady=14)
        self.paned_img.add(b, minsize=380, stretch="always")
        self._lbl(b, "hdr", "i2p_hdr", anchor="w", padx=12, pady=8).pack(fill="x")
        self._action_bar(b, "btn_create_pdf_img", self.crea_pdf_da_immagini, self.pulisci_i2p, on="card", h=40, big=False, padx=0, pady=6)
        self._open_btn(b, "btn_open_i2p", "i2p").pack(side="bottom", fill="x")
        self.var_fit_a4 = tk.BooleanVar(value=True)
        self._check(b, "chk_fit_a4", self.var_fit_a4).pack(side="bottom", fill="x", pady=4)
        ctrl = self._frame(b, "frame")
        ctrl.pack(fill="x", side="bottom", pady=6)
        for tkey, cmd, var in [("btn_add_imgs", self.aggiungi_immagini_pdf, "ok"), ("btn_remove", self.rimuovi_immagine_pdf, "danger"),
                               ("btn_up", self.muovi_immagine_su, "neutral"), ("btn_down", self.muovi_immagine_giu, "neutral")]:
            self._btn(ctrl, tkey, cmd, var, h=34).pack(side="left", padx=3)
        self.lb_imgs = self._list(b)
        self.lb_imgs.pack(fill="both", expand=True, pady=8)

    # ---- scheda 5
    def _build_tab_sicurezza(self, p):
        self.btn_esegui_sec = self._action_bar(p, "btn_exec_sec", self.esegui_sicurezza_pdf, self.pulisci_scheda5)
        card = self._frame(p, "frameb", padx=20, pady=14)
        card.pack(fill="both", expand=True, side="top", padx=12, pady=6)
        self._lbl(card, "hdr", "sec_1", anchor="w", padx=12, pady=8).pack(fill="x")
        _, self.lbl_sec_file_info = self._file_row(card, "btn_choose_pdf", self.scegli_pdf_sicurezza)
        self._lbl(card, "hdr", "sec_2", anchor="w", padx=12, pady=8).pack(fill="x", pady=6)
        box = self._frame(card, "frame", pady=10, padx=10)
        box.pack(fill="x")
        self.var_sec_mode = tk.StringVar(value="proteggi")
        self._radio(box, "rb_protect", self.var_sec_mode, "proteggi", self._aggiorna_stato_sicurezza).pack(fill="x", pady=4)
        self._radio(box, "rb_unlock", self.var_sec_mode, "sblocca", self._aggiorna_stato_sicurezza).pack(fill="x", pady=4)
        grid = self._frame(box, "frame", pady=10)
        grid.pack(fill="x")
        self.lbl_pwd1 = self._lbl(grid, "lblb", "lbl_pwd1", anchor="w", width=18)
        self.lbl_pwd1.grid(row=0, column=0, sticky="w", pady=4)
        self.entry_pwd1 = self._entry(grid, show="•", width=34)
        self.entry_pwd1.grid(row=0, column=1, sticky="w", pady=4, ipady=4)
        self.lbl_pwd2 = self._lbl(grid, "lblb", "lbl_pwd2", anchor="w", width=18)
        self.lbl_pwd2.grid(row=1, column=0, sticky="w", pady=4)
        self.entry_pwd2 = self._entry(grid, show="•", width=34)
        self.entry_pwd2.grid(row=1, column=1, sticky="w", pady=4, ipady=4)
        self.var_show_pwd = tk.BooleanVar(value=False)
        self._check(box, "chk_show_pwd", self.var_show_pwd, self._toggle_mostra_password).pack(anchor="w", pady=4)
        self._open_btn(card, "btn_open_sec", "sec").pack(fill="x", pady=6)

    # ---- scheda 6
    def _build_tab_ocr_num(self, p):
        self.paned_ocr_num = self._paned(p, 0.52)
        a = self._frame(self.paned_ocr_num, "frameb", padx=16, pady=14)
        self.paned_ocr_num.add(a, minsize=420, stretch="always")
        self._lbl(a, "hdr", "ocr_hdr", anchor="w", padx=12, pady=8).pack(fill="x")
        bar = self._frame(a, "frame")
        bar.pack(fill="x", side="bottom", pady=(6, 0))
        self._btn(bar, "btn_clear", self.pulisci_ocr, "neutral", h=36).pack(side="left", padx=(0, 6))
        self._open_btn(bar, "btn_open_ocr", "ocr").pack(side="left", fill="x", expand=True)
        brow = self._frame(a, "frame")
        brow.pack(fill="x", side="bottom", pady=6)
        self._btn(brow, "btn_ocr_text_only", self.esegui_ocr_solo_testo, "ok").pack(side="left", expand=True, fill="x", padx=3)
        self._btn(brow, "btn_run_ocr", self.esegui_ocr_pdf, "primary").pack(side="right", expand=True, fill="x", padx=3)
        _, self.lbl_ocr_file = self._file_row(a, "btn_choose_ocr", self.scegli_file_ocr)
        lr = self._frame(a, "frame", pady=6)
        lr.pack(fill="x")
        self._lbl(lr, "lblb", "lbl_ocr_lang").pack(side="left")
        self.var_ocr_lang = tk.StringVar(value="ita+eng")
        lr2 = self._frame(a, "frame")
        lr2.pack(fill="x")
        for row, items in ((lr, [("ita+eng", "IT+EN"), ("ita", "IT"), ("eng", "EN")]),
                           (lr2, [("fra", "FR"), ("spa", "ES"), ("rus", "RU"), ("rus+eng", "RU+EN")])):
            for code, lbl in items:
                self._radio(row, None, self.var_ocr_lang, code, text=lbl).pack(side="left", padx=6)
        self.txt_ocr_preview = None
        tbar_holder = self._frame(a, "frame")
        tbar_holder.pack(fill="both", expand=True, pady=(8, 0))
        self.txt_ocr_preview = self._text(tbar_holder, height=6)
        self._text_toolbar(tbar_holder, self.txt_ocr_preview)
        self.txt_ocr_preview.pack(fill="both", expand=True)

        b = self._frame(self.paned_ocr_num, "frameb", padx=16, pady=14)
        self.paned_ocr_num.add(b, minsize=380, stretch="always")
        self._lbl(b, "hdr", "num_hdr", anchor="w", padx=12, pady=8).pack(fill="x")
        self._action_bar(b, "btn_run_num", self.esegui_numerazione_pdf, self.pulisci_num, on="card", h=40, big=False, padx=0, pady=6)
        self._open_btn(b, "btn_open_num", "num").pack(side="bottom", fill="x")
        _, self.lbl_num_file = self._file_row(b, "btn_choose_num", self.scegli_pdf_numerazione)
        r1 = self._frame(b, "frame", pady=6)
        r1.pack(fill="x")
        self._lbl(r1, "lblb", "lbl_num_pos", anchor="w").pack(anchor="w")
        self.var_num_pos = tk.StringVar(value="bottom_center")
        for val in ("bottom_center", "bottom_right", "bottom_left", "top_right"):
            self._radio(r1, "pos_" + val, self.var_num_pos, val).pack(fill="x", pady=1)
        r2 = self._frame(b, "frame", pady=6)
        r2.pack(fill="x")
        self._lbl(r2, "lblb", "lbl_num_fmt", anchor="w").pack(anchor="w")
        self.var_num_fmt = tk.StringVar(value="n_of_t")
        for val, key in [("n", "fmt_n"), ("n_of_t", "fmt_n_of_t"), ("pag_n_di_t", "fmt_pag_n_di_t")]:
            self._radio(r2, key, self.var_num_fmt, val).pack(fill="x", pady=1)
        self.var_skip_first = tk.BooleanVar(value=False)
        self._check(b, "chk_skip_first", self.var_skip_first).pack(fill="x", pady=8)

    # ---- scheda 7
    def _build_tab_traduttore(self, p):
        card = self._frame(p, "frameb", padx=18, pady=12)
        card.pack(fill="both", expand=True, padx=12, pady=8)
        self._lbl(card, "hdr", "tr_hdr", anchor="w", padx=12, pady=8).pack(fill="x")
        self.btn_run_tr = self._action_bar(card, "btn_run_tr", self.esegui_traduzione, self.pulisci_scheda7, on="card", h=40, big=False, padx=0, pady=4)
        row2 = self._frame(card, "frame", pady=4)
        row2.pack(fill="x", side="bottom")
        self._btn(row2, "btn_save_tr_pdf", self.salva_traduzione_pdf, "ok", h=36).pack(side="left", padx=4)
        self._open_btn(row2, "btn_open_tr_pdf", "tr").pack(side="left", padx=4)

        top = self._frame(card, "frame", pady=8)
        top.pack(fill="x")
        self._btn(top, "btn_load_tr_file", self.carica_testo_traduzione, h=34).pack(side="left")
        self._lbl(top, "lblb", "lbl_src_lang", padx=10).pack(side="left")
        self.var_src_lang = tk.StringVar(value="AUTO")
        self.cb_src = ttk.Combobox(top, textvariable=self.var_src_lang, values=["AUTO", "IT", "EN", "FR", "ES", "RU"], width=6,
                                   state="readonly", style="FDC.TCombobox")
        self.cb_src.pack(side="left")
        self.lbl_detected_lang = self._lbl(top, "muted", padx=10)
        self.lbl_detected_lang.pack(side="left")
        self._btn(top, "btn_swap", self.inverti_traduzione, "neutral", h=34).pack(side="left", padx=6)
        self._lbl(top, "lblb", "lbl_target_lang", padx=8).pack(side="left")
        self.var_target_lang = tk.StringVar(value="EN")
        ttk.Combobox(top, textvariable=self.var_target_lang, values=["EN", "FR", "ES", "IT", "RU"], width=6, state="readonly",
                     style="FDC.TCombobox").pack(side="left")
        top2 = self._frame(card, "frame")
        top2.pack(fill="x")
        self._lbl(top2, "lblb", "lbl_tr_mode", padx=4).pack(side="left")
        self.var_tr_mode = tk.StringVar(value="full")
        self._radio(top2, "tr_mode_full", self.var_tr_mode, "full").pack(side="left", padx=8)
        self._radio(top2, "tr_mode_clean", self.var_tr_mode, "clean").pack(side="left", padx=8)

        self.tr_split = self._paned(card, 0.5)
        self.tr_split.pack_configure(padx=0, pady=6)
        for side in ("orig", "out"):
            holder = self._frame(self.tr_split, "frame")
            self.tr_split.add(holder, minsize=300, stretch="always")
            txt = self._text(holder, height=10)
            self._text_toolbar(holder, txt, paste=(side == "orig"), save=(side == "out"))
            txt.pack(fill="both", expand=True)
            setattr(self, f"txt_tr_{side}", txt)
        self.txt_tr_orig.bind("<KeyRelease>", self._on_orig_text_change)
        self.txt_tr_orig.bind("<<Paste>>", lambda e: self.root.after(80, self._on_orig_text_change))

    # ---------------------------------------------------------------- finestre
    def _layout_header(self, _e=None):
        need = self.title_box.winfo_reqwidth() + self.tools_box.winfo_reqwidth() + 70
        wide = self.header_frame.winfo_width() >= need
        if wide == self._hdr_wide:
            return
        self._hdr_wide = wide
        if wide:
            self.tools_box.grid_configure(row=0, column=1, columnspan=1, sticky="e", pady=0)
        else:
            self.tools_box.grid_configure(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

    def _fit_tabs(self):
        """Adatta le schede alla larghezza: prima riduce font e margini, poi passa a etichette corte (nulla viene tagliato)."""
        avail = self.notebook.winfo_width() - 10
        if avail < 300:
            return
        top = max(9, self.fs - 1)
        options = ([("long", sz, 12) for sz in range(top, 7, -1)] + [("long", 8, 8), ("long", 8, 5)] +
                   [("short", sz, 10) for sz in range(top, 7, -1)] + [("short", 8, 5)])
        chosen = options[-1]
        for kind, sz, pad in options:
            f = tkfont.Font(family=UI_FONT, size=sz, weight="bold")
            labels = [self._tr(("tab_" if kind == "long" else "tab_s") + str(i)) for i in range(1, 8)]
            if sum(f.measure(lb) + 2 * pad + 8 for lb in labels) <= avail:
                chosen = (kind, sz, pad)
                break
        if chosen != self._tab_cfg:
            self._tab_cfg = chosen
            self.style.configure("TNotebook.Tab", font=(UI_FONT, chosen[1], "bold"), padding=[chosen[2], 6])
            for i in range(7):
                self.notebook.tab(i, text=self._tr(("tab_" if chosen[0] == "long" else "tab_s") + str(i + 1)))

    def apri_manuale(self, section=0):
        ManualDialog(self.root, self, section)

    def apri_impostazioni(self):
        SettingsDialog(self.root, self)

    def apri_termini(self):
        TermsDialog(self.root, self, read_only=True)

    def apri_supporto(self):
        SupportDialog(self.root, self)

    # ------------------------------------------------------------- tema/lingua
    def _style_widget(self, w, role, o):
        P = self.pal
        base, _, suf = role.partition("_")
        bg = {"app": P["bg_app"], "sub": P["bg_sub"], "hdr": P["bg_header"]}.get(suf, P["bg_card"])
        txt = self._tr(o["tkey"]) if o.get("tkey") else None
        if base == "frame":
            w.configure(bg=bg)
        elif base == "frameb":
            w.configure(bg=bg, highlightbackground=P["border"], highlightthickness=1, bd=0)
        elif base in ("lbl", "lblb", "muted"):
            kw = dict(bg=bg, fg=P["fg_muted"] if base == "muted" else P["fg"], font=self.f_lbl if base == "lbl" else self.f_b)
            if txt is not None:
                kw["text"] = txt
            w.configure(**kw)
        elif base == "hdr":
            kw = dict(bg=P["bg_sub"], fg=P["fg"], font=self.f_b)
            if txt is not None:
                kw["text"] = txt
            w.configure(**kw)
        elif base in ("radio", "check"):
            text = o.get("text") or txt
            kw = dict(bg=bg, fg=P["fg"], selectcolor=P["input_bg"], activebackground=bg, activeforeground=P["fg"], font=self.f_lbl)
            if text is not None:
                kw["text"] = text
            w.configure(**kw)
        elif base == "entry":
            w.configure(bg=P["input_bg"], fg=P["input_fg"], insertbackground=P["input_fg"], font=self.f_b, relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["accent"],
                        disabledbackground=P["bg_sub"], disabledforeground=P["fg_muted"])
        elif base == "text":
            w.configure(bg=P["input_bg"], fg=P["input_fg"], insertbackground=P["input_fg"], font=self.f_small, relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["accent"],
                        selectbackground=P["accent"], selectforeground=P["on_accent"], padx=8, pady=6)
        elif base == "list":
            w.configure(bg=P["bg_card"], fg=P["fg"], selectbackground=P["accent"], selectforeground=P["on_accent"], font=self.f_lbl)
        elif base == "paned":
            w.configure(bg=P["bg_app"])
        elif base == "btn":
            on_bg = {"app": P["bg_app"], "hdr": P["bg_header"], "sub": P["bg_sub"]}.get(o.get("on"), P["bg_card"])
            w.set_style(colors=self._variant_colors(o["variant"]), text=txt, font=self.f_big if o.get("big") else (self.f_xs if o.get("small") else self.f_btn), parent_bg=on_bg)
        elif base == "scroll":
            w.configure(bg=P["bg_app"])
            w.canvas.configure(bg=P["bg_app"])
            w.inner.configure(bg=P["bg_app"])
        elif base == "title":
            w.configure(bg=P["bg_header"], fg=P["header_fg"] if P["hc"] else "#ffffff", font=(UI_FONT, min(19, self.fs + 5), "bold"))
        elif base == "subtitle":
            w.configure(bg=P["bg_header"], fg=P["header_sub"], font=self.f_small, text=self._tr("app_sub"))
        elif base == "status":
            w.configure(bg=P["bg_app"], fg=P["fg_muted"], font=self.f_b)
        elif base == "footer":
            w.configure(bg=P["bg_sub"], fg=P["fg"], font=self.f_small_b, text=self._tr("footer_local"))
        elif base == "footerlink":
            w.configure(bg=P["bg_sub"], fg=P["accent"], font=(UI_FONT, max(9, self.fs - 1), "underline"))

    def apply_theme_and_fonts(self):
        self.pal = P = THEMES.get(self.theme, THEMES["light"])
        fs = self.fs = max(9, min(int(self.font_size), 15))
        self.f_lbl, self.f_b = (UI_FONT, fs), (UI_FONT, fs, "bold")
        self.f_small, self.f_small_b = (UI_FONT, max(9, fs - 1)), (UI_FONT, max(9, fs - 1), "bold")
        self.f_btn, self.f_big = (UI_FONT, max(9, fs - 1), "bold"), (UI_FONT, fs + 1, "bold")
        self.f_xs = (UI_FONT, max(8, fs - 2), "bold")

        self.root.configure(bg=P["bg_app"])
        st = self.style
        st.configure("TNotebook", background=P["bg_app"], borderwidth=0)
        st.configure("TNotebook.Tab", background=P["bg_sub"], foreground=P["fg"], borderwidth=0)
        st.map("TNotebook.Tab", background=[("selected", P["accent"])], foreground=[("selected", P["on_accent"])])
        st.configure("Horizontal.TProgressbar", background=P["accent"], troughcolor=P["bg_sub"], bordercolor=P["border"],
                     lightcolor=P["accent"], darkcolor=P["accent"], thickness=10)
        st.configure("TScrollbar", background=P["bg_sub"], troughcolor=P["bg_card"], bordercolor=P["border"], arrowcolor=P["fg"])
        st.configure("FDC.TCombobox", fieldbackground=P["input_bg"], background=P["bg_sub"], foreground=P["input_fg"],
                     arrowcolor=P["fg"], bordercolor=P["border"], selectbackground=P["input_bg"], selectforeground=P["input_fg"])
        st.map("FDC.TCombobox", fieldbackground=[("readonly", P["input_bg"])], foreground=[("readonly", P["input_fg"])])
        for opt, val in [("background", P["input_bg"]), ("foreground", P["input_fg"]),
                         ("selectBackground", P["accent"]), ("selectForeground", P["on_accent"])]:
            self.root.option_add(f"*TCombobox*Listbox.{opt}", val)

        for w, role, o in self._themed:
            self._style_widget(w, role, o)
        for i, key in enumerate(["tab_1", "tab_2", "tab_3", "tab_4", "tab_5", "tab_6", "tab_7"]):
            self.notebook.tab(i, text=self._tr(key))
        self._tab_cfg, self._hdr_wide = None, None
        self.root.after_idle(self._fit_tabs)
        self.root.after_idle(self._layout_header)
        if not self.lbl_stato.cget("text") or self.lbl_stato.cget("text") in (TRANSLATIONS["it"]["ready"], TRANSLATIONS["en"]["ready"]):
            self.lbl_stato.configure(text=self._tr("ready"))
        self._refresh_dynamic()

    def _refresh_dynamic(self):
        """Ricostruisce tutte le etichette che dipendono dallo stato (usa solo lo stato, mai il widget)."""
        t, pg = self._tr, self._tr("pages_abbr")

        def file_txt(path, extra):
            return t("no_file") if not path else f"📄 {os.path.basename(path)} ({extra})"

        tot = sum(self._pagecount.get(f, 0) for f in self.lista_percorsi)
        self.lbl_totale_pagine.configure(text=t("total_pages", total=tot))
        self.lbl_pagine_singolo.configure(text=t("page_rot_info", pages=self._info1[0], rot=self._info1[1]) if self._info1 else t("page_rot_empty"))
        if not self.img_anteprima:
            self.lbl_img.configure(image="", text=t("prev_placeholder"))
        if not self.img_split_anteprima:
            self.lbl_split_img.configure(image="", text=t("split_prev_ph"))
        self.lbl_split_file_info.configure(text=file_txt(self.split_pdf_path, f"{self.split_page_count} {pg}"))
        self.lbl_split_page_counter.configure(text=t("page_counter", cur=self.split_current_page + 1, tot=self.split_page_count)
                                              if self.split_pdf_path else t("page_counter", cur="-", tot="-"))
        self.lbl_comp_file_info.configure(text=file_txt(self.comp_pdf_path, f"{self.comp_n_pages} {pg} — {format_size(self.comp_orig_size)}"))
        if self.comp_stats:
            self.lbl_comp_stats.configure(text=t("comp_stats", **self.comp_stats))
        elif self.comp_pdf_path:
            self.lbl_comp_stats.configure(text=t("comp_stats", orig=format_size(self.comp_orig_size), comp="-", save="-"))
        else:
            self.lbl_comp_stats.configure(text=t("comp_stats_empty"))
        self.lbl_p2i_info.configure(text=t("no_pdf_sel") if not self.pdf2img_path else file_txt(self.pdf2img_path, f"{self.pdf2img_pages} {pg}"))
        self.lbl_sec_file_info.configure(text=file_txt(self.sec_pdf_path, "🔒" if self.sec_protected else f"{self._pagecount.get(self.sec_pdf_path, 0)} {pg}"))
        self.lbl_ocr_file.configure(text=t("no_file") if not self.ocr_source_path else f"📄 {os.path.basename(self.ocr_source_path)}")
        self.lbl_num_file.configure(text=file_txt(self.num_pdf_path, f"{self.num_page_count} {pg}"))
        self.lbl_detected_lang.configure(text=t("lbl_detected_lang", lang=self.detected_lang_code or "-"))
        self._refresh_lists()
        for sf in self.scrollframes:
            sf.after_idle(sf.fit)

    def _refresh_lists(self):
        sel = self.lb_files.curselection()
        self.lb_files.delete(0, tk.END)
        for f in self.lista_percorsi:
            self.lb_files.insert(tk.END, f"  📄  {os.path.basename(f)}")
        if sel and sel[0] < len(self.lista_percorsi):
            self.lb_files.selection_set(sel[0])
        self.lb_imgs.delete(0, tk.END)
        for f in self.img2pdf_files:
            self.lb_imgs.insert(tk.END, f"  🖼️  {os.path.basename(f)}")

    def _balance_split_panes(self):
        self.root.update_idletasks()
        for pane, ratio in self.panes:
            if id(pane) in self._balanced:
                continue
            try:
                total_w = pane.winfo_width()
                if total_w > 400:
                    pane.sash_place(0, int(total_w * ratio), 0)
                    self._balanced.add(id(pane))
            except tk.TclError:
                pass

    # ========================================================================
    # INFRASTRUTTURA: coda UI, task in background, notifiche, apertura file
    # ========================================================================
    def _post(self, fn):
        """Mette in coda una funzione da eseguire nel thread della GUI (thread-safe)."""
        self._q.put(fn)

    def _poll(self):
        while True:
            try:
                fn = self._q.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception:
                log.exception("Errore in callback UI")
        self.root.after(40, self._poll)

    def _ui_status(self, text, kind=None):
        P = self.pal
        color = {"ok": P["ok"], "err": P["err"], "warn": P["warn"]}.get(kind, P["fg_muted"])
        self.lbl_stato.configure(text=text, fg=color)

    def _progress(self, value, maximum=None):
        def apply():
            if str(self.progress.cget("mode")) != "determinate":
                self.progress.stop()
                self.progress.configure(mode="determinate")
            if maximum is not None:
                self.progress.configure(maximum=maximum)
            self.progress.configure(value=value)
        self._post(apply)

    def _toast(self, text, kind="ok", ms=4500):
        P = self.pal
        bg = {"ok": P["ok"], "warn": P["warn"], "err": P["err"]}.get(kind, P["ok"])
        self.toast.configure(text=text, bg=bg, fg="#ffffff" if _is_dark(bg) else "#000000", font=self.f_b,
                             wraplength=520, justify="left")
        self.toast.place(relx=1.0, rely=1.0, x=-24, y=-96, anchor="se")
        self.toast.lift()
        if self._toast_job:
            self.root.after_cancel(self._toast_job)
        self._toast_job = self.root.after(ms, self.toast.place_forget)

    def _warn(self, msg, title_key="d_warn"):
        messagebox.showwarning(self._tr(title_key), msg)

    def _err(self, msg):
        messagebox.showerror(self._tr("d_error"), msg)

    def _run(self, status, work, on_ok=None):
        """Esegue `work()` in un thread; al termine chiama `on_ok(risultato)` nel thread GUI."""
        if self._busy:
            self._toast(self._tr("m_busy"), "warn")
            return
        self._busy = True
        self._ui_status(status)
        self.progress.configure(mode="indeterminate")
        self.progress.start(12)
        self.root.configure(cursor="watch")

        def target():
            res, err = None, None
            try:
                res = work()
            except Exception as e:  # noqa: BLE001
                err = e
            self._post(lambda: self._task_end(res, err, on_ok))
        threading.Thread(target=target, daemon=True).start()

    def _task_end(self, res, err, on_ok):
        self._busy = False
        self.progress.stop()
        self.progress.configure(mode="determinate", value=0)
        self.root.configure(cursor="")
        self._ui_status(self._tr("ready"))
        if err is not None:
            if isinstance(err, UserError):
                self._warn(str(err))
            else:
                log.error("Errore operazione", exc_info=err)
                self._ui_status(str(err).splitlines()[0] if str(err) else "Error", "err")
                self._err(str(err))
            return
        if on_ok:
            try:
                on_ok(res)
            except Exception as e:  # noqa: BLE001
                log.exception("Errore post-operazione")
                self._err(str(e))

    def _done(self, key, path, msg_key, **kw):
        if key and path:
            self._set_last(key, path)
        msg = self._tr(msg_key, **kw)
        self._toast(msg, "ok")
        self._ui_status("✔ " + msg.splitlines()[0], "ok")

    def _set_last(self, key, path):
        self.last[key] = path
        if key in self.open_btns:
            self.open_btns[key].set_style(state="normal")

    def _reset_last(self, *keys):
        for k in keys:
            self.last.pop(k, None)
            if k in self.open_btns:
                self.open_btns[k].set_style(state="disabled")

    def _open_last(self, key):
        path = self.last.get(key)
        if path and os.path.exists(path):
            try:
                open_path(path)
            except OSError as e:
                self._err(str(e))

    # ---- file helpers
    def _open_doc(self, path):
        """Apre un PDF (usa la password inserita in precedenza se protetto)."""
        doc = pymupdf.open(path)
        if doc.needs_pass:
            pwd = self._pwds.get(path)
            if not pwd or not doc.authenticate(pwd):
                doc.close()
                raise UserError(self._tr("m_protected"))
        return doc

    def _probe_pdf(self, path):
        """(GUI) Verifica il PDF; chiede la password se serve. Ritorna n° pagine o None."""
        try:
            with pymupdf.open(path) as d:
                if d.needs_pass:
                    pwd = self._pwds.get(path)
                    if not pwd or not d.authenticate(pwd):
                        pwd = simpledialog.askstring(self._tr("d_protected"), self._tr("m_pwd_prompt", name=os.path.basename(path)),
                                                     show="•", parent=self.root)
                        if not pwd:
                            return None
                        if not d.authenticate(pwd):
                            self._warn(self._tr("m_pwd_wrong"))
                            return None
                        self._pwds[path] = pwd
                n = d.page_count
            self._pagecount[path] = n
            return n
        except Exception as e:  # noqa: BLE001
            self._err(f"{os.path.basename(path)}\n{e}")
            return None

    def _ask_pdf(self):
        return filedialog.askopenfilename(filetypes=[(self._tr("ft_pdf"), "*.pdf")])

    def _ask_out(self, initial, sources=(), ext=".pdf", ft="ft_pdf"):
        out = filedialog.asksaveasfilename(defaultextension=ext, initialfile=initial, filetypes=[(self._tr(ft), "*" + ext)])
        if not out:
            return None
        if any(same_path(out, s) for s in sources):
            self._warn(self._tr("m_same_file"))
            return None
        return out

    def _adatta_immagine_label(self, pil_img, target):
        target.update_idletasks()
        avail_w, avail_h = max(140, target.winfo_width() - 12), max(140, target.winfo_height() - 12)
        w, h = pil_img.size
        scale = min(avail_w / float(w), avail_h / float(h), 1.0) if w > 0 and h > 0 else 1.0
        if scale < 1.0:
            pil_img = pil_img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(pil_img)

    @staticmethod
    def _pix_to_image(pix):
        return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    def _cleared(self, quiet=False):
        self._refresh_dynamic()
        if not quiet:
            self._toast(self._tr("m_cleared"), "ok", 2200)
            self._ui_status(self._tr("ready"))

    @staticmethod
    def _clear_entry(entry):
        st = str(entry.cget("state"))
        entry.configure(state="normal")
        entry.delete(0, tk.END)
        entry.configure(state=st)

    # ---- utilità per le aree di testo
    def _copy_text(self, widget):
        txt = widget.get("1.0", tk.END).strip()
        if not txt:
            self._toast(self._tr("m_nothing_text"), "warn", 2500)
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(txt)
        self._toast(self._tr("m_copied"), "ok", 2200)

    def _paste_into(self, widget):
        try:
            data = self.root.clipboard_get()
        except tk.TclError:
            return
        widget.insert(tk.INSERT, data)
        if widget is self.txt_tr_orig:
            self._on_orig_text_change()

    def _clear_text(self, widget):
        widget.delete("1.0", tk.END)
        if widget is self.txt_tr_orig:
            self._on_orig_text_change()

    def _save_txt(self, widget):
        txt = widget.get("1.0", tk.END).strip()
        if not txt:
            self._toast(self._tr("m_nothing_text"), "warn", 2500)
            return
        path = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[(self._tr("ft_txt"), "*.txt")])
        if path:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(txt)
                self._toast(self._tr("m_saved"), "ok", 2500)
            except OSError as e:
                self._err(str(e))

    # ========================================================================
    # SCHEDA 1 — UNISCI & WORD
    # ========================================================================
    def aggiungi(self):
        files = filedialog.askopenfilenames(filetypes=[(self._tr("ft_pdf"), "*.pdf")])
        first = None
        for f in files:
            if f in self.lista_percorsi or self._probe_pdf(f) is None:
                continue
            self.lista_percorsi.append(f)
            self.rotazioni[f] = 0
            if first is None:
                first = len(self.lista_percorsi) - 1
        if first is not None:
            self.aggiorna_view(first)

    def rimuovi(self):
        sel = self.lb_files.curselection()
        if not sel:
            return
        p = self.lista_percorsi.pop(sel[0])
        self.rotazioni.pop(p, None)
        self._reset_preview1()
        self.aggiorna_view(min(sel[0], len(self.lista_percorsi) - 1) if self.lista_percorsi else None)

    def svuota_lista(self, ask=True):
        if ask and self.lista_percorsi and not messagebox.askyesno(self._tr("d_confirm"), self._tr("m_confirm_clear_list")):
            return
        self.lista_percorsi.clear()
        self.rotazioni.clear()
        self._reset_preview1()
        self.aggiorna_view()

    def _reset_preview1(self):
        self.img_anteprima, self._info1 = None, None
        self.lbl_img.configure(image="")

    def pulisci_scheda1(self, quiet=False):
        self.svuota_lista(ask=False)
        self._reset_last("merge", "docx")
        self._cleared(quiet)

    def aggiorna_view(self, select_idx=None):
        self._refresh_dynamic()
        if select_idx is not None and 0 <= select_idx < len(self.lista_percorsi):
            self.lb_files.selection_clear(0, tk.END)
            self.lb_files.selection_set(select_idx)
            self.lb_files.see(select_idx)
            self.mostra_anteprima()

    def muovi_su(self):
        self._sposta(self.lb_files, self.lista_percorsi, -1, self.aggiorna_view)

    def muovi_giu(self):
        self._sposta(self.lb_files, self.lista_percorsi, +1, self.aggiorna_view)

    @staticmethod
    def _sposta(listbox, items, delta, refresh):
        sel = listbox.curselection()
        if not sel:
            return
        i, j = sel[0], sel[0] + delta
        if 0 <= j < len(items):
            items[i], items[j] = items[j], items[i]
            refresh(j)

    def mostra_menu_contestuale(self, event):
        if self.lista_percorsi:  # seleziona l'elemento sotto il cursore (prima agiva su quello sbagliato)
            idx = self.lb_files.nearest(event.y)
            self.lb_files.selection_clear(0, tk.END)
            self.lb_files.selection_set(idx)
            self.mostra_anteprima()
        menu = tk.Menu(self.root, tearoff=0, font=(UI_FONT, self.fs))
        menu.add_command(label=self._tr("btn_add_pdf"), command=self.aggiungi)
        if self.lb_files.curselection():
            menu.add_command(label=self._tr("btn_remove"), command=self.rimuovi)
            menu.add_separator()
            menu.add_command(label=self._tr("btn_rotate"), command=self.ruota_file)
            menu.add_command(label=self._tr("btn_to_word"), command=self.converti_in_word)
        menu.add_separator()
        menu.add_command(label=self._tr("ctx_clear_list"), command=self.svuota_lista, foreground="red")
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def mostra_anteprima(self, event=None):
        sel = self.lb_files.curselection()
        if not sel or sel[0] >= len(self.lista_percorsi):
            return
        path = self.lista_percorsi[sel[0]]
        deg = self.rotazioni.get(path, 0)
        try:
            with self._open_doc(path) as doc:
                n = doc.page_count
                pix = doc.load_page(0).get_pixmap(matrix=pymupdf.Matrix(1, 1).prerotate(deg))
            photo = self._adatta_immagine_label(self._pix_to_image(pix), self.lbl_img)
            self.lbl_img.configure(image=photo, text="")
            self.img_anteprima = photo
            self._info1 = (n, deg)
            self.lbl_pagine_singolo.configure(text=self._tr("page_rot_info", pages=n, rot=deg))
        except Exception as e:  # noqa: BLE001
            self.img_anteprima = None
            self.lbl_img.configure(image="", text=self._tr("prev_error", err=e))

    def ruota_file(self):
        sel = self.lb_files.curselection()
        if sel:
            p = self.lista_percorsi[sel[0]]
            self.rotazioni[p] = (self.rotazioni.get(p, 0) + 90) % 360
            self.mostra_anteprima()

    def unisci(self):
        if not self.lista_percorsi:
            self._warn(self._tr("m_add_pdf"))
            return
        out = self._ask_out("Unito_FDC_Utility.pdf", self.lista_percorsi)
        if not out:
            return
        files = [(p, self.rotazioni.get(p, 0)) for p in self.lista_percorsi]  # copia: il thread non tocca lo stato GUI

        def work():
            self._progress(0, len(files))
            out_doc = pymupdf.open()
            try:
                for i, (p, deg) in enumerate(files):
                    with self._open_doc(p) as src:
                        if deg:
                            for page in src:
                                page.set_rotation((page.rotation + deg) % 360)
                        out_doc.insert_pdf(src)
                    self._progress(i + 1)
                out_doc.save(out, garbage=4, deflate=True)
            finally:
                out_doc.close()
            return out
        self._run(self._tr("st_merge"), work, lambda r: self._done("merge", r, "ok_merge"))

    def converti_in_word(self):
        if not HAS_PDF2DOCX:
            self._err(self._tr("m_lib_missing", lib="pdf2docx"))
            return
        sel = self.lb_files.curselection()
        if not sel:
            self._warn(self._tr("m_select_list_pdf"))
            return
        pdf = self.lista_percorsi[sel[0]]
        out = self._ask_out(os.path.splitext(os.path.basename(pdf))[0] + ".docx", ext=".docx", ft="ft_word")
        if not out:
            return
        pwd = self._pwds.get(pdf)

        def work():
            from pdf2docx import Converter  # import pesante: solo quando serve
            cv = Converter(pdf, password=pwd) if pwd else Converter(pdf)
            try:
                cv.convert(out, start=0, end=None)
            finally:
                cv.close()
            return out
        self._run(self._tr("st_word"), work, lambda r: self._done("docx", r, "ok_word"))

    # ========================================================================
    # SCHEDA 2 — DIVIDI / PAGINE
    # ========================================================================
    def _aggiorna_stato_campo_pagine(self):
        self.entry_range.config(state="disabled" if self.var_split_mode.get() == "singole" else "normal")

    def scegli_pdf_pagine(self):
        path = self._ask_pdf()
        if not path:
            return
        n = self._probe_pdf(path)
        if n is None:
            return
        self.split_pdf_path, self.split_page_count, self.split_current_page = path, n, 0
        self.img_split_anteprima = None
        self._refresh_dynamic()
        self._render_split_preview()

    def pulisci_scheda2(self, quiet=False):
        self.split_pdf_path, self.split_page_count, self.split_current_page = None, 0, 0
        self.img_split_anteprima = None
        self.lbl_split_img.configure(image="")
        self._clear_entry(self.entry_range)
        self.var_split_mode.set("estrai")
        self._aggiorna_stato_campo_pagine()
        for b in (self.btn_prev_page, self.btn_next_page):
            b.set_style(state="disabled")
        self._reset_last("split")
        self._cleared(quiet)

    def _render_split_preview(self):
        if not self.split_pdf_path or self.split_page_count <= 0:
            return
        try:
            with self._open_doc(self.split_pdf_path) as doc:
                pix = doc.load_page(self.split_current_page).get_pixmap(matrix=pymupdf.Matrix(1, 1))
            photo = self._adatta_immagine_label(self._pix_to_image(pix), self.lbl_split_img)
            self.lbl_split_img.configure(image=photo, text="")
            self.img_split_anteprima = photo
            self.lbl_split_page_counter.configure(text=self._tr("page_counter", cur=self.split_current_page + 1, tot=self.split_page_count))
            self.btn_prev_page.set_style(state="normal" if self.split_current_page > 0 else "disabled")
            self.btn_next_page.set_style(state="normal" if self.split_current_page < self.split_page_count - 1 else "disabled")
        except Exception as e:  # noqa: BLE001
            self.img_split_anteprima = None
            self.lbl_split_img.configure(image="", text=self._tr("prev_error", err=e))

    def pagina_precedente_split(self):
        if self.split_current_page > 0:
            self.split_current_page -= 1
            self._render_split_preview()

    def pagina_successiva_split(self):
        if self.split_current_page < self.split_page_count - 1:
            self.split_current_page += 1
            self._render_split_preview()

    def esegui_operazione_pagine(self):
        src = self.split_pdf_path
        if not src:
            self._warn(self._tr("m_select_pdf"))
            return
        mode, base = self.var_split_mode.get(), os.path.splitext(os.path.basename(src))[0]
        if mode == "singole":
            out_dir = filedialog.askdirectory(title=self._tr("ttl_dest_dir"))
            if not out_dir:
                return

            def work():
                with self._open_doc(src) as doc:
                    tot = doc.page_count
                    self._progress(0, tot)
                    for i in range(tot):
                        single = pymupdf.open()
                        try:
                            single.insert_pdf(doc, from_page=i, to_page=i)
                            single.save(os.path.join(out_dir, f"{base}_pag_{i + 1:03d}.pdf"), garbage=4, deflate=True)
                        finally:
                            single.close()
                        self._progress(i + 1)
                return out_dir, tot
            self._run(self._tr("st_split"), work, lambda r: self._done("split", r[0], "ok_split", n=r[1]))
            return

        try:
            indices = parse_page_ranges(self.entry_range.get(), self.split_page_count)
        except RangeError as e:
            self._warn(self._tr(e.key, **e.kw), "d_range")
            return
        if mode == "elimina" and len(indices) >= self.split_page_count:
            self._warn(self._tr("m_del_all"))
            return
        out = self._ask_out(base + ("_estratto.pdf" if mode == "estrai" else "_ridotto.pdf"), [src])
        if not out:
            return

        def work():
            with self._open_doc(src) as doc:
                drop = set(indices)
                keep = indices if mode == "estrai" else [i for i in range(doc.page_count) if i not in drop]
                doc.select(keep)  # molto più veloce del vecchio ciclo insert_pdf pagina per pagina
                doc.save(out, garbage=4, deflate=True)
            return out
        self._run(self._tr("st_pages"), work, lambda r: self._done("split", r, "ok_pages"))

    # ========================================================================
    # SCHEDA 3 — COMPRIMI
    # ========================================================================
    def scegli_pdf_compressione(self):
        path = self._ask_pdf()
        if not path:
            return
        n = self._probe_pdf(path)
        if n is None:
            return
        self.comp_pdf_path, self.comp_n_pages, self.comp_orig_size = path, n, os.path.getsize(path)
        self.comp_stats = None
        self._refresh_dynamic()

    def pulisci_scheda3(self, quiet=False):
        self.comp_pdf_path, self.comp_n_pages, self.comp_orig_size, self.comp_stats = None, 0, 0, None
        self.var_comp_level.set("media")
        self._reset_last("comp")
        self._cleared(quiet)

    # (soglia DPI, DPI di arrivo, qualità JPEG, lato massimo px per il metodo di riserva)
    _COMP_LEVELS = {"media": (151, 150, 75, 1600), "alta": (97, 96, 55, 1100)}

    def _shrink_images(self, doc, level):
        thr, target, quality, max_dim = self._COMP_LEVELS[level]
        if hasattr(doc, "rewrite_images"):  # PyMuPDF >= 1.24.2: ricampiona davvero in base ai DPI
            try:
                doc.rewrite_images(dpi_threshold=thr, dpi_target=target, quality=quality)
                return
            except Exception:  # noqa: BLE001
                log.warning("rewrite_images non riuscito, uso il metodo di riserva", exc_info=True)
        self._ricampiona_immagini_doc(doc, max_dim, quality)

    @staticmethod
    def _ricampiona_immagini_doc(doc, max_dim, quality):
        """Metodo di riserva. Salta immagini con trasparenza/1-bit e ripulisce i filtri vecchi (DecodeParms ecc.)."""
        done = set()
        for page in doc:
            for info in page.get_images(full=True):
                xref, smask, bpc = info[0], info[1], info[4]
                if xref in done or xref <= 0 or smask > 0 or bpc == 1:
                    continue
                done.add(xref)
                try:
                    base = doc.extract_image(xref)
                    if not base or not base.get("image"):
                        continue
                    im = Image.open(io.BytesIO(base["image"]))
                    gray = im.mode in ("L", "LA")
                    im = im.convert("L" if gray else "RGB")
                    w, h = im.size
                    if max(w, h) > max_dim:
                        k = max_dim / float(max(w, h))
                        im = im.resize((max(1, int(w * k)), max(1, int(h * k))), Image.Resampling.LANCZOS)
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=quality, optimize=True)
                    data = buf.getvalue()
                    if len(data) >= len(base["image"]):
                        continue
                    doc.update_stream(xref, data, new=False, compress=False)
                    for key, val in (("Filter", "/DCTDecode"), ("ColorSpace", "/DeviceGray" if gray else "/DeviceRGB"),
                                     ("BitsPerComponent", "8"), ("Width", str(im.width)), ("Height", str(im.height)),
                                     ("DecodeParms", "null"), ("Decode", "null")):
                        doc.xref_set_key(xref, key, val)
                except Exception:  # noqa: BLE001
                    continue

    def comprimi_pdf(self):
        src = self.comp_pdf_path
        if not src:
            self._warn(self._tr("m_select_pdf"))
            return
        out = self._ask_out(os.path.splitext(os.path.basename(src))[0] + "_compresso.pdf", [src])
        if not out:
            return
        level = self.var_comp_level.get()

        def work():
            with self._open_doc(src) as doc:
                if level in self._COMP_LEVELS:
                    self._shrink_images(doc, level)
                doc.save(out, garbage=4, deflate=True, clean=True)
            orig, new, same = os.path.getsize(src), os.path.getsize(out), False
            if new >= orig:  # mai restituire un file più grande dell'originale
                shutil.copyfile(src, out)
                new, same = orig, True
            return out, orig, new, same

        def ok(r):
            out_, orig, new, same = r
            diff = orig - new
            delta = f"-{format_size(diff)} ({diff / orig * 100:.1f}%)" if diff > 0 else "0 B (0.0%)"
            self.comp_stats = dict(orig=format_size(orig), comp=format_size(new), save=delta)
            self._refresh_dynamic()
            self._done("comp", out_, "comp_same" if same else "ok_comp", orig=format_size(orig), comp=format_size(new), delta=delta)
        self._run(self._tr("st_comp"), work, ok)

    # ========================================================================
    # SCHEDA 4 — PDF <-> IMMAGINI
    # ========================================================================
    def _aggiorna_stato_p2i_pagine(self):
        self.entry_p2i_range.config(state="normal" if self.var_p2i_mode.get() == "selected" else "disabled")

    def scegli_pdf_per_immagini(self):
        path = self._ask_pdf()
        if not path:
            return
        n = self._probe_pdf(path)
        if n is not None:
            self.pdf2img_path, self.pdf2img_pages = path, n
            self._refresh_dynamic()

    def pulisci_p2i(self, quiet=False):
        self.pdf2img_path, self.pdf2img_pages = None, 0
        self._clear_entry(self.entry_p2i_range)
        self.var_p2i_mode.set("all")
        self._aggiorna_stato_p2i_pagine()
        self._reset_last("imgdir")
        self._cleared(quiet)

    def esporta_pdf_in_immagini(self):
        src = self.pdf2img_path
        if not src:
            self._warn(self._tr("m_select_pdf"))
            return
        try:
            pages = parse_page_ranges(self.entry_p2i_range.get(), self.pdf2img_pages) if self.var_p2i_mode.get() == "selected" \
                else list(range(self.pdf2img_pages))
        except RangeError as e:
            self._warn(self._tr(e.key, **e.kw), "d_range")
            return
        out_dir = filedialog.askdirectory(title=self._tr("ttl_img_dir"))
        if not out_dir:
            return
        fmt, dpi = self.var_img_fmt.get(), int(self.var_img_dpi.get())
        base, ext = os.path.splitext(os.path.basename(src))[0], ("jpg" if fmt == "JPG" else "png")

        def work():
            z = dpi / 72.0
            self._progress(0, len(pages))
            with self._open_doc(src) as doc:
                for step, idx in enumerate(pages):
                    pix = doc.load_page(idx).get_pixmap(matrix=pymupdf.Matrix(z, z))
                    target = os.path.join(out_dir, f"{base}_pag_{idx + 1:03d}.{ext}")
                    img = self._pix_to_image(pix)
                    if fmt == "JPG":
                        img.save(target, format="JPEG", quality=92, optimize=True, dpi=(dpi, dpi))
                    else:
                        img.save(target, format="PNG", dpi=(dpi, dpi))
                    self._progress(step + 1)
            return out_dir, len(pages)
        self._run(self._tr("st_p2i", fmt=fmt, dpi=dpi), work, lambda r: self._done("imgdir", r[0], "ok_p2i", n=r[1], fmt=fmt))

    def aggiungi_immagini_pdf(self):
        files = filedialog.askopenfilenames(filetypes=[(self._tr("ft_images"), "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff *.gif")])
        for f in files:
            if f not in self.img2pdf_files:
                self.img2pdf_files.append(f)
        self._refresh_lists()

    def rimuovi_immagine_pdf(self):
        sel = self.lb_imgs.curselection()
        if sel:
            self.img2pdf_files.pop(sel[0])
            self._refresh_lists()
            if self.img2pdf_files:
                self.lb_imgs.selection_set(min(sel[0], len(self.img2pdf_files) - 1))

    def _refresh_img_after_move(self, idx):
        self._refresh_lists()
        self.lb_imgs.selection_clear(0, tk.END)
        self.lb_imgs.selection_set(idx)

    def muovi_immagine_su(self):
        self._sposta(self.lb_imgs, self.img2pdf_files, -1, self._refresh_img_after_move)

    def muovi_immagine_giu(self):
        self._sposta(self.lb_imgs, self.img2pdf_files, +1, self._refresh_img_after_move)

    def pulisci_i2p(self, quiet=False):
        self.img2pdf_files.clear()
        self._reset_last("i2p")
        self._cleared(quiet)

    def crea_pdf_da_immagini(self):
        if not self.img2pdf_files:
            self._warn(self._tr("m_add_img"))
            return
        out = self._ask_out("Immagini_FDC_Utility.pdf", self.img2pdf_files)
        if not out:
            return
        imgs, fit = list(self.img2pdf_files), self.var_fit_a4.get()

        def work():
            self._progress(0, len(imgs))
            doc = pymupdf.open()
            try:
                for i, path in enumerate(imgs):
                    with Image.open(path) as im:
                        fmt = im.format
                        dpi = int((im.info.get("dpi") or (96, 96))[0] or 96)
                        img = ImageOps.exif_transpose(im)  # rispetta l'orientamento delle foto da smartphone
                        if fmt == "JPEG" and img.mode in ("RGB", "L"):
                            buf, kw = io.BytesIO(), dict(format="JPEG", quality=95)
                        else:
                            img = img.convert("RGBA" if "A" in img.mode or img.mode == "P" else "RGB")
                            buf, kw = io.BytesIO(), dict(format="PNG")
                        img.save(buf, **kw)
                        w, h = img.size
                    if fit:
                        pw, ph = pymupdf.paper_size("a4")
                        pw, ph = (ph, pw) if w > h else (pw, ph)
                        page = doc.new_page(width=pw, height=ph)
                        rect = pymupdf.Rect(18, 18, pw - 18, ph - 18)
                    else:
                        pw, ph = w * 72.0 / max(dpi, 36), h * 72.0 / max(dpi, 36)
                        page = doc.new_page(width=pw, height=ph)
                        rect = page.rect
                    page.insert_image(rect, stream=buf.getvalue(), keep_proportion=True)
                    self._progress(i + 1)
                doc.save(out, garbage=4, deflate=True)
            finally:
                doc.close()
            return out
        self._run(self._tr("st_i2p"), work, lambda r: self._done("i2p", r, "ok_i2p"))

    # ========================================================================
    # SCHEDA 5 — PROTEGGI / SBLOCCA
    # ========================================================================
    def _aggiorna_stato_sicurezza(self):
        widgets = (self.lbl_pwd2, self.entry_pwd2)
        for w in widgets:
            (w.grid if self.var_sec_mode.get() == "proteggi" else w.grid_remove)()

    def _toggle_mostra_password(self):
        ch = "" if self.var_show_pwd.get() else "•"
        self.entry_pwd1.config(show=ch)
        self.entry_pwd2.config(show=ch)

    def scegli_pdf_sicurezza(self):
        path = self._ask_pdf()
        if not path:
            return
        try:
            with pymupdf.open(path) as d:
                prot = bool(d.needs_pass)
                n = 0 if prot else d.page_count
        except Exception as e:  # noqa: BLE001
            self._err(str(e))
            return
        self.sec_pdf_path, self.sec_protected, self._pagecount[path] = path, prot, n
        if prot:
            self.var_sec_mode.set("sblocca")
            self._aggiorna_stato_sicurezza()
        self._refresh_dynamic()

    def pulisci_scheda5(self, quiet=False):
        self.sec_pdf_path, self.sec_protected = None, False
        self._clear_entry(self.entry_pwd1)
        self._clear_entry(self.entry_pwd2)
        self.var_sec_mode.set("proteggi")
        self.var_show_pwd.set(False)
        self._toggle_mostra_password()
        self._aggiorna_stato_sicurezza()
        self._reset_last("sec")
        self._cleared(quiet)

    def esegui_sicurezza_pdf(self):
        src = self.sec_pdf_path
        if not src:
            self._warn(self._tr("m_select_pdf"))
            return
        pwd, mode = self.entry_pwd1.get(), self.var_sec_mode.get()
        base = os.path.splitext(os.path.basename(src))[0]
        if mode == "proteggi":
            if not pwd:
                self._warn(self._tr("m_pwd_missing"))
                return
            if pwd != self.entry_pwd2.get():
                self._warn(self._tr("m_pwd_mismatch"))
                return
            out = self._ask_out(f"{base}_protetto.pdf", [src])
            if not out:
                return

            def work():
                with pymupdf.open(src) as doc:
                    if doc.needs_pass:
                        raise UserError(self._tr("m_already_prot"))
                    perm = int(pymupdf.PDF_PERM_ACCESSIBILITY | pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_COPY)
                    doc.save(out, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=pwd, owner_pw=pwd, permissions=perm, deflate=True)
                return out
            self._run(self._tr("st_protect"), work, lambda r: self._done("sec", r, "ok_protect"))
        else:
            out = self._ask_out(f"{base}_sbloccato.pdf", [src])
            if not out:
                return

            def work():
                with pymupdf.open(src) as doc:
                    if doc.needs_pass and not doc.authenticate(pwd):
                        raise UserError(self._tr("m_pwd_wrong"))
                    # BUGFIX: senza PDF_ENCRYPT_NONE PyMuPDF mantiene la cifratura e il file resterebbe protetto
                    doc.save(out, encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=4, deflate=True)
                return out
            self._run(self._tr("st_unlock"), work, lambda r: self._done("sec", r, "ok_unlock"))

    # ========================================================================
    # SCHEDA 6 — OCR & NUMERAZIONE
    # ========================================================================
    OCR_DPI = 300

    def scegli_file_ocr(self):
        path = filedialog.askopenfilename(filetypes=[(self._tr("ft_img_pdf"), "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff *.pdf")])
        if not path:
            return
        if path.lower().endswith(".pdf") and self._probe_pdf(path) is None:
            return
        self.ocr_source_path = path
        self._refresh_dynamic()

    def pulisci_ocr(self, quiet=False):
        self.ocr_source_path = None
        self.txt_ocr_preview.delete("1.0", tk.END)
        self._reset_last("ocr")
        self._cleared(quiet)

    def _check_ocr_ready(self):
        if not self.ocr_source_path:
            self._warn(self._tr("m_ocr_pick"))
            return False
        if not HAS_PYTESSERACT:
            self._err(self._tr("m_lib_missing", lib="pytesseract"))
            return False
        self.tesseract_ok = self.tesseract_ok or configure_tesseract_path()
        if not self.tesseract_ok:
            self._err(self._tr("m_tess_missing"))
            return False
        return True

    def esegui_ocr_solo_testo(self):
        if self._check_ocr_ready():
            self._avvia_ocr(None)

    def esegui_ocr_pdf(self):
        if not self._check_ocr_ready():
            return
        out = self._ask_out(os.path.splitext(os.path.basename(self.ocr_source_path))[0] + "_ricercabile.pdf", [self.ocr_source_path])
        if out:
            self._avvia_ocr(out)

    def _ocr_source(self, src):
        """Ritorna (n_pagine, generatore di (immagine PIL, dpi)); le pagine sono renderizzate una alla volta."""
        if src.lower().endswith(".pdf"):
            doc = self._open_doc(src)
            n, z = doc.page_count, self.OCR_DPI / 72.0

            def gen():
                try:
                    for page in doc:
                        yield self._pix_to_image(page.get_pixmap(matrix=pymupdf.Matrix(z, z))), self.OCR_DPI
                finally:
                    doc.close()
            return n, gen()
        with Image.open(src) as im:
            dpi = int((im.info.get("dpi") or (300, 300))[0] or 300)
            img = ImageOps.exif_transpose(im).convert("RGB")
        return 1, iter([(img, max(72, dpi))])

    def _avvia_ocr(self, out):
        src, requested = self.ocr_source_path, self.var_ocr_lang.get()
        lang_shown = resolve_tesseract_lang(requested)[0]

        def work():
            lang, fallback = resolve_tesseract_lang(requested)
            wanted = [x.strip() for x in requested.split("+") if x.strip()]
            if fallback and not any(x in lang.split("+") for x in wanted):
                raise UserError(self._tr("m_ocr_lang_missing", langs=", ".join(wanted)))
            n, pages = self._ocr_source(src)
            out_doc, texts = (pymupdf.open() if out else None), []
            try:
                self._progress(0, n)
                for i, (img, dpi) in enumerate(pages):
                    if out_doc is None:
                        texts.append(pytesseract.image_to_string(img, lang=lang).strip())
                    else:
                        # un solo passaggio OCR: dal PDF prodotto ricavo anche il testo (prima l'OCR girava due volte)
                        data = pytesseract.image_to_pdf_or_hocr(img, lang=lang, extension="pdf", config=f"--dpi {dpi}")
                        with pymupdf.open(stream=data, filetype="pdf") as pd:
                            texts.append(pd[0].get_text("text").strip())
                            out_doc.insert_pdf(pd)
                    self._progress(i + 1)
                if out_doc is not None:
                    out_doc.save(out, garbage=4, deflate=True)
            finally:
                if out_doc is not None:
                    out_doc.close()
            return "\n\n---\n\n".join(t for t in texts if t), lang, fallback

        def ok(r):
            text, lang, fallback = r
            self.txt_ocr_preview.delete("1.0", tk.END)
            self.txt_ocr_preview.insert("1.0", text or self._tr("ocr_none"))
            if out:
                self._set_last("ocr", out)
            note = ("\n" + self._tr("ocr_fallback", lang=lang)) if fallback else ""
            self._done(None, None, "ok_ocr_pdf" if out else "ok_ocr_text")
            if note:
                self._toast(self._tr("ok_ocr_pdf" if out else "ok_ocr_text") + note, "ok", 6000)
        self._run(self._tr("st_ocr", lang=lang_shown), work, ok)

    def scegli_pdf_numerazione(self):
        path = self._ask_pdf()
        if not path:
            return
        n = self._probe_pdf(path)
        if n is not None:
            self.num_pdf_path, self.num_page_count = path, n
            self._refresh_dynamic()

    def pulisci_num(self, quiet=False):
        self.num_pdf_path, self.num_page_count = None, 0
        self.var_num_pos.set("bottom_center")
        self.var_num_fmt.set("n_of_t")
        self.var_skip_first.set(False)
        self._reset_last("num")
        self._cleared(quiet)

    def esegui_numerazione_pdf(self):
        src = self.num_pdf_path
        if not src:
            self._warn(self._tr("m_select_pdf"))
            return
        out = self._ask_out(os.path.splitext(os.path.basename(src))[0] + "_numerato.pdf", [src])
        if not out:
            return
        pos, fmt, skip, lang = self.var_num_pos.get(), self.var_num_fmt.get(), self.var_skip_first.get(), self.lang

        def work():
            with self._open_doc(src) as doc:
                tot = doc.page_count
                self._progress(0, tot)
                for i, page in enumerate(doc):
                    if not (skip and i == 0):
                        num, total = (i if skip else i + 1), (tot - 1 if skip else tot)
                        if fmt == "n":
                            label = f"{num}"
                        elif fmt == "n_of_t":
                            label = f"{num} / {total}"
                        else:
                            label = f"Pag. {num} di {total}" if lang == "it" else f"Page {num} of {total}"
                        tw = pymupdf.get_text_length(label, fontname="helv", fontsize=10)
                        r = page.rect  # rettangolo VISIBILE (già ruotato)
                        if pos == "bottom_center":
                            x, y = r.x0 + (r.width - tw) / 2.0, r.y1 - 20
                        elif pos == "bottom_right":
                            x, y = r.x1 - 28 - tw, r.y1 - 20
                        elif pos == "bottom_left":
                            x, y = r.x0 + 28, r.y1 - 20
                        else:
                            x, y = r.x1 - 28 - tw, r.y0 + 28
                        # BUGFIX: sulle pagine ruotate il testo finiva di lato/fuori posto
                        page.insert_text(pymupdf.Point(x, y) * page.derotation_matrix, label, fontsize=10,
                                         fontname="helv", color=(0.15, 0.15, 0.15), rotate=page.rotation)
                    self._progress(i + 1)
                doc.save(out, garbage=4, deflate=True)
            return out
        self._run(self._tr("st_num"), work, lambda r: self._done("num", r, "ok_num"))

    # ========================================================================
    # SCHEDA 7 — TRADUTTORE
    # ========================================================================
    def _on_orig_text_change(self, event=None):
        txt = self.txt_tr_orig.get("1.0", tk.END).strip()
        self.detected_lang_code = detect_language_code(txt) if txt else None
        self.lbl_detected_lang.configure(text=self._tr("lbl_detected_lang", lang=self.detected_lang_code or "-"))

    def carica_testo_traduzione(self):
        path = filedialog.askopenfilename(filetypes=[
            (self._tr("ft_docs"), "*.pdf *.docx *.doc *.txt"), (self._tr("ft_pdf"), "*.pdf"),
            (self._tr("ft_word"), "*.docx *.doc"), (self._tr("ft_txt"), "*.txt")])
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".pdf":
                if self._probe_pdf(path) is None:
                    return
                with self._open_doc(path) as doc:
                    content = "\n\n".join(page.get_text("text") for page in doc).strip()
            elif ext in (".docx", ".doc"):
                content = extract_text_from_word_file(path)
                if ext == ".doc":
                    self._toast(self._tr("m_doc_legacy"), "warn", 6500)
            else:
                with open(path, "r", encoding="utf-8", errors="replace") as f:
                    content = f.read().strip()
        except Exception as e:  # noqa: BLE001
            self._err(str(e))
            return
        self.txt_tr_orig.delete("1.0", tk.END)
        self.txt_tr_orig.insert("1.0", content)
        self._on_orig_text_change()

    def pulisci_scheda7(self, quiet=False):
        self.txt_tr_orig.delete("1.0", tk.END)
        self.txt_tr_out.delete("1.0", tk.END)
        self.detected_lang_code = None
        self.var_src_lang.set("AUTO")
        self._reset_last("tr")
        self._cleared(quiet)

    def inverti_traduzione(self):
        src = self.var_src_lang.get()
        old_src = (self.detected_lang_code or "IT") if src == "AUTO" else src
        old_dst = self.var_target_lang.get()
        out = self.txt_tr_out.get("1.0", tk.END).strip()
        if out:
            self.txt_tr_orig.delete("1.0", tk.END)
            self.txt_tr_orig.insert("1.0", out)
            self.txt_tr_out.delete("1.0", tk.END)
        self.var_src_lang.set(old_dst)
        self.var_target_lang.set(old_src)
        self._on_orig_text_change()

    def _argos_mods(self):
        """Importa Argos Translate al primo utilizzo (è la libreria più lenta da caricare)."""
        if self._argos is None:
            self._post(lambda: self._ui_status(self._tr("st_engine")))
            import argostranslate.package as _pk
            import argostranslate.translate as _tr
            self._argos = (_pk, _tr)
        return self._argos

    def _find_argos(self, s, d):
        installed = self._argos_mods()[1].get_installed_languages() or []
        fl = next((x for x in installed if getattr(x, "code", None) == s), None)
        tl = next((x for x in installed if getattr(x, "code", None) == d), None)
        return fl.get_translation(tl) if fl is not None and tl is not None else None

    def _get_translator(self, s, d):
        """Con cache: prima veniva rifatto l'indice dei pacchetti (rete!) per OGNI paragrafo."""
        key = (s, d)
        if key in self._argos_cache:
            return self._argos_cache[key]
        tr = self._find_argos(s, d)
        if tr is None:
            try:
                self._post(lambda: self._ui_status(self._tr("st_model", src=s.upper(), dst=d.upper())))
                if not self._argos_index:
                    self._argos_mods()[0].update_package_index()
                    self._argos_index = True
                pkg = next((p for p in (self._argos_mods()[0].get_available_packages() or [])
                            if p is not None and p.from_code == s and p.to_code == d), None)
                if pkg is not None:
                    self._argos_mods()[0].install_from_path(pkg.download())
                    tr = self._find_argos(s, d)
            except Exception as e:  # noqa: BLE001
                log.warning("Download modello fallito: %s", e)
                raise UserError(self._tr("m_tr_model", src=s.upper(), dst=d.upper())) from e
        self._argos_cache[key] = tr
        return tr

    def _translate_text_local(self, text, s, d):
        if s == d:
            return text
        tr = self._get_translator(s, d)
        if tr is not None:
            return tr.translate(text)
        if s != "en" and d != "en":  # niente pacchetto diretto (es. IT<->FR): passa da EN
            t1, t2 = self._get_translator(s, "en"), self._get_translator("en", d)
            if t1 is not None and t2 is not None:
                return t2.translate(t1.translate(text))
        raise UserError(self._tr("m_tr_model", src=s.upper(), dst=d.upper()))

    def esegui_traduzione(self):
        text = self.txt_tr_orig.get("1.0", tk.END).strip()
        if not text:
            self._warn(self._tr("m_text_empty"))
            return
        if not HAS_ARGOS:
            self._err(self._tr("m_lib_missing", lib="argostranslate"))
            return
        s = self.var_src_lang.get()
        s = (self.detected_lang_code or detect_language_code(text)) if s == "AUTO" else s
        s, d, mode = s.lower(), self.var_target_lang.get().strip().lower(), self.var_tr_mode.get()
        if s == d:
            self._warn(self._tr("m_tr_same", code=s.upper()))
            return

        def work():
            t = text
            if mode == "clean":  # unisce le righe spezzate (tipico dei PDF) e toglie i trattini di sillabazione
                t = re.sub(r"-\n(?=\w)", "", t)
                t = re.sub(r"(?<!\n)\n(?!\n)", " ", t)
                t = re.sub(r"[ \t]+", " ", t)
                t = re.sub(r"\n{3,}", "\n\n", t).strip()
            paras, out = t.split("\n\n"), []
            for i, para in enumerate(paras):
                out.append(self._translate_text_local(para, s, d) if para.strip() else "")
                self._progress(i + 1, len(paras))
            return "\n\n".join(out)

        def ok(res):
            self.txt_tr_out.delete("1.0", tk.END)
            self.txt_tr_out.insert("1.0", res)
            self._done(None, None, "ok_tr", src=s.upper(), dst=d.upper())
        self._run(self._tr("st_translate"), work, ok)

    def salva_traduzione_pdf(self):
        text = self.txt_tr_out.get("1.0", tk.END).strip()
        if not text:
            self._warn(self._tr("m_no_translation"))
            return
        out = self._ask_out("Traduzione_FDC_Utility.pdf")
        if not out:
            return
        try:
            write_text_pdf(text, out)
        except FontError:
            self._warn(self._tr("m_font_missing"))
            return
        except Exception as e:  # noqa: BLE001
            self._err(str(e))
            return
        self._done("tr", out, "ok_tr_pdf")

    # ========================================================================
    # PULIZIA GLOBALE
    # ========================================================================
    def pulisci_tutto(self):
        if self._busy:
            self._toast(self._tr("m_busy"), "warn")
            return
        if not messagebox.askyesno(self._tr("d_confirm"), self._tr("m_confirm_clear_all")):
            return
        for fn in (self.pulisci_scheda1, self.pulisci_scheda2, self.pulisci_scheda3, self.pulisci_p2i, self.pulisci_i2p,
                   self.pulisci_scheda5, self.pulisci_ocr, self.pulisci_num, self.pulisci_scheda7):
            fn(quiet=True)
        self._pwds.clear()  # per sicurezza le password inserite non restano in memoria
        self._pagecount.clear()
        self._cleared(quiet=True)
        self._toast(self._tr("m_cleared_all"), "ok", 3000)
        self._ui_status(self._tr("ready"))


def install_translation_models():
    """Modalità senza interfaccia, usata dall'installer (--install-models):
    scarica i modelli di traduzione IT/FR/ES/RU <-> EN. Restituisce 0 se è andato tutto bene."""
    try:
        import argostranslate.package as pk
        import argostranslate.translate as atr
    except Exception as e:  # noqa: BLE001
        log.warning("Argos Translate non disponibile: %s", e)
        return 1
    try:
        pk.update_package_index()
        available = pk.get_available_packages() or []
    except Exception as e:  # noqa: BLE001
        log.warning("Indice modelli non raggiungibile: %s", e)
        return 1

    def installed_pair(s, d):
        langs = atr.get_installed_languages() or []
        fl = next((x for x in langs if getattr(x, "code", None) == s), None)
        tl = next((x for x in langs if getattr(x, "code", None) == d), None)
        return fl is not None and tl is not None and fl.get_translation(tl) is not None

    failed = 0
    pairs = [(a, b) for lang in ("it", "fr", "es", "ru") for a, b in ((lang, "en"), ("en", lang))]
    for s, d in pairs:
        try:
            if installed_pair(s, d):
                continue
            pkg = next((p for p in available if p.from_code == s and p.to_code == d), None)
            if pkg is None:
                raise RuntimeError("pacchetto non trovato")
            pk.install_from_path(pkg.download())
            log.info("Modello %s -> %s installato", s, d)
        except Exception as e:  # noqa: BLE001
            failed += 1
            log.warning("Modello %s -> %s non installato: %s", s, d, e)
    return 1 if failed else 0


def main():
    setup_logging()
    _fix_std_streams()
    if "--install-models" in sys.argv:
        sys.exit(install_translation_models())
    if sys.platform.startswith("win"):
        try:  # raggruppa la barra delle applicazioni sotto la TUA icona (non quella di python.exe)
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("FDCSviluppo.FDCPDFUtility")
        except Exception:  # noqa: BLE001
            pass
        try:  # nitidezza su schermi HiDPI
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:  # noqa: BLE001
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:  # noqa: BLE001
                pass

    root = tk.Tk()
    root.withdraw()                       # la finestra principale resta nascosta finché non è pronta
    apply_app_icon(root)                  # icona predefinita per tutte le finestre, prima di crearne altre
    pick_ui_font(root)
    splash = SplashScreen(root, quick_lang())
    splash_t0 = time.time()
    splash.pump()                         # <- la schermata di avvio è visibile da subito

    state = {"err": None}

    def work():                           # librerie pesanti in un thread: lo splash resta animato
        try:
            path = find_splash_logo() or find_icon_path()
            if path:
                try:
                    splash.pil_icon = load_icon_image(path, splash.icon_px)
                except Exception as e:  # noqa: BLE001
                    log.warning("Immagine dello splash non caricata (%s): %s", path, e)
            else:
                log.warning("icona.ico / splash_logo.png non trovati accanto al programma")
            load_libraries(lambda key, pct: splash.set(splash.txt.get(key, key), pct))
        except BaseException as e:  # noqa: BLE001
            state["err"] = e
    t = threading.Thread(target=work, daemon=True)
    t.start()
    while t.is_alive():
        splash.pump()
        time.sleep(0.012)
    if state["err"] is not None:
        splash.destroy()
        if isinstance(state["err"], ImportError):
            _fatal_import(state["err"])
        raise state["err"]

    app = FDCPDFUtilityApp(root, splash=splash)
    splash.light = True      # da qui lo splash NON deve far partire i dialoghi dell'app (es. Termini): finirebbero dietro di lui
    splash.set(splash.txt["ready"], 100)
    splash.finish()
    while time.time() - splash_t0 < SPLASH_SECONDS:     # la schermata di avvio dura almeno 3 secondi
        splash.pump()
        time.sleep(0.012)
    app.show()
    splash.destroy()
    root.mainloop()


if __name__ == "__main__":
    main()
