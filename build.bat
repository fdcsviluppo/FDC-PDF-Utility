@echo off
setlocal EnableDelayedExpansion
REM ==========================================================================
REM  FDC PDF Utility - costruisce l'eseguibile e l'installer
REM  Requisiti (una tantum): Python 3.11/3.12 a 64 bit, Inno Setup 6.3+ (https://jrsoftware.org/isinfo.php)
REM  Uso: doppio clic su build.bat. Risultato: release\FDC_PDF_Utility_Setup_<versione>.exe
REM ==========================================================================
cd /d "%~dp0"

echo [1/5] Installo le librerie Python...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt || goto :err

echo [2/5] Leggo la versione e preparo i testi dei Termini...
set APPVER=
for /f "delims=" %%v in ('python installer\prepare.py') do set APPVER=%%v
if "%APPVER%"=="" goto :err
echo     Versione: %APPVER%

if not exist LICENSE (
  echo     Scarico il testo ufficiale della licenza AGPL-3.0...
  curl -L -o LICENSE https://www.gnu.org/licenses/agpl-3.0.txt || goto :err
)

echo [3/5] Costruisco il programma con PyInstaller...
set EXTRA=
if exist icona.ico set EXTRA=!EXTRA! --icon icona.ico --add-data "icona.ico;."
if exist splash_logo.png set EXTRA=!EXTRA! --add-data "splash_logo.png;."
REM include per intero i pacchetti (se installati) che PyInstaller non rileva da solo
for %%P in (pymupdf pdf2docx argostranslate ctranslate2 sentencepiece sacremoses stanza minisbd) do (
  python -c "import importlib.util,sys;sys.exit(0 if importlib.util.find_spec('%%P') else 1)" && set EXTRA=!EXTRA! --collect-all %%P
)
python -m PyInstaller --noconfirm --clean --windowed --name "FDC PDF Utility" !EXTRA! FDC_PDF_Utility.py || goto :err

echo [4/5] Costruisco l'installer con Inno Setup...
set ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe
if not exist "%ISCC%" set ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe
if not exist "%ISCC%" (
  echo Inno Setup non trovato. Installalo da https://jrsoftware.org/isinfo.php e rilancia.
  goto :err
)
"%ISCC%" /DAppVersion=%APPVER% installer\FDC_PDF_Utility.iss || goto :err

echo [5/5] Calcolo l'impronta SHA-256 da pubblicare accanto al download...
certutil -hashfile "release\FDC_PDF_Utility_Setup_%APPVER%.exe" SHA256

echo.
echo FATTO. Installer: release\FDC_PDF_Utility_Setup_%APPVER%.exe
pause
exit /b 0

:err
echo.
echo ERRORE: la costruzione si e' interrotta. Leggi il messaggio sopra.
pause
exit /b 1
