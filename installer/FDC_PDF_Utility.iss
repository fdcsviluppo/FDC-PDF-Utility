; ============================================================================
; FDC PDF Utility - installer (Inno Setup 6.3 o successivo)
; Compila con build.bat (passa la versione con /DAppVersion=...).
; Cosa fa il setup, in automatico:
;   1. installa il programma (con tutte le librerie Python già incluse);
;   2. scarica e installa Microsoft Visual C++ Runtime (se manca);
;   3. scarica e installa Tesseract OCR (se manca) + dati lingua IT/FR/ES/RU (EN è già incluso);
;   4. (opzionale, attivo di default) scarica i modelli di traduzione offline IT/FR/ES/RU <-> EN.
; Se manca la connessione internet l'utente può proseguire comunque: il programma funziona,
; ma OCR e traduzione resteranno non disponibili finché i componenti non vengono installati.
; ============================================================================

#ifndef AppVersion
  #define AppVersion "2.1"
#endif
#define AppName "FDC PDF Utility"
#define AppExe "FDC PDF Utility.exe"
#define AppPublisher "FDC Sviluppo"
#define AppURL "https://fdcsviluppo.github.io"
#define RepoURL "https://github.com/fdcsviluppo/FDC-PDF-Utility"

[Setup]
AppId={{4017854B-910D-49EE-B30B-3F4877133CB5}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
AppPublisherURL={#AppURL}
AppSupportURL={#RepoURL}/issues
AppUpdatesURL={#RepoURL}/releases
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
OutputDir=..\release
OutputBaseFilename=FDC_PDF_Utility_Setup_{#AppVersion}
#if FileExists("..\icona.ico")
SetupIconFile=..\icona.ico
#endif
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=admin
CloseApplications=yes

[Languages]
Name: "italian"; MessagesFile: "compiler:Languages\Italian.isl"; LicenseFile: "TERMINI_IT.txt"
Name: "english"; MessagesFile: "compiler:Default.isl"; LicenseFile: "TERMS_EN.txt"

[CustomMessages]
italian.TaskGroupExtra=Componenti aggiuntivi:
italian.TaskModels=Scarica subito i modelli di traduzione offline (richiede internet, può occupare centinaia di MB)
italian.StatusModels=Download dei modelli di traduzione in corso (può richiedere diversi minuti)...
italian.InstallingVC=Installazione di Microsoft Visual C++ Runtime...
italian.InstallingTess=Installazione di Tesseract OCR...
italian.DownloadFail=Non è stato possibile scaricare alcuni componenti necessari (controlla la connessione internet).%n%nVuoi continuare comunque l'installazione? Senza questi componenti l'OCR potrebbe non funzionare.%n%nDettaglio: %1
english.TaskGroupExtra=Additional components:
english.TaskModels=Download offline translation models now (needs internet, may take hundreds of MB)
english.StatusModels=Downloading translation models (this may take several minutes)...
english.InstallingVC=Installing Microsoft Visual C++ Runtime...
english.InstallingTess=Installing Tesseract OCR...
english.DownloadFail=Some required components could not be downloaded (check your internet connection).%n%nDo you want to continue the installation anyway? Without these components OCR may not work.%n%nDetails: %1

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "models"; Description: "{cm:TaskModels}"; GroupDescription: "{cm:TaskGroupExtra}"

[Files]
Source: "..\dist\{#AppName}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\THIRD_PARTY_LICENSES.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "TERMINI_IT.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "TERMS_EN.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
; I modelli si installano per l'utente che usa il programma (runasoriginaluser), non per l'amministratore.
Filename: "{app}\{#AppExe}"; Parameters: "--install-models"; StatusMsg: "{cm:StatusModels}"; Tasks: models; Flags: runhidden runasoriginaluser waituntilterminated
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent

[Code]
const
  { Fonti ufficiali. Per sicurezza extra puoi indicare l'hash SHA-256 di ogni file come terzo parametro
    di DownloadPage.Add (calcolalo con: certutil -hashfile file.exe SHA256). Se è vuoto il controllo è saltato. }
  VCREDIST_URL = 'https://aka.ms/vs/17/release/vc_redist.x64.exe';
  TESS_URL     = 'https://github.com/tesseract-ocr/tesseract/releases/download/5.5.3/tesseract-ocr-w64-setup-5.5.3.20260724.exe';
  TESSDATA_URL = 'https://github.com/tesseract-ocr/tessdata_fast/raw/main/';

var
  DownloadPage: TDownloadWizardPage;
  NeedVC, NeedTess, AnyDownload: Boolean;

function OnDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
begin
  if Progress = ProgressMax then
    Log(Format('Scaricato: %s', [FileName]));
  Result := True;
end;

procedure InitializeWizard;
begin
  DownloadPage := CreateDownloadPage(SetupMessage(msgWizardPreparing), SetupMessage(msgPreparingDesc), @OnDownloadProgress);
end;

function TessDir: String;
begin
  Result := ExpandConstant('{commonpf64}\Tesseract-OCR');
end;

function VCInstalled: Boolean;
var
  V: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM64, 'SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64', 'Installed', V) and (V = 1);
end;

procedure AddLang(const Code: String);
begin
  if not FileExists(TessDir + '\tessdata\' + Code + '.traineddata') then
  begin
    DownloadPage.Add(TESSDATA_URL + Code + '.traineddata', Code + '.traineddata', '');
    AnyDownload := True;
  end;
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if CurPageID = wpReady then
  begin
    NeedVC := not VCInstalled;
    NeedTess := not FileExists(TessDir + '\tesseract.exe');
    AnyDownload := False;
    DownloadPage.Clear;
    if NeedVC then
    begin
      DownloadPage.Add(VCREDIST_URL, 'vc_redist.x64.exe', '');
      AnyDownload := True;
    end;
    if NeedTess then
    begin
      DownloadPage.Add(TESS_URL, 'tesseract-setup.exe', '');
      AnyDownload := True;
    end;
    { inglese (eng) è già incluso nell'installer di Tesseract }
    AddLang('ita');
    AddLang('fra');
    AddLang('spa');
    AddLang('rus');
    if AnyDownload then
    begin
      DownloadPage.Show;
      try
        try
          DownloadPage.Download;
        except
          if DownloadPage.AbortedByUser then
            Result := False
          else
            Result := (SuppressibleMsgBox(FmtMessage(CustomMessage('DownloadFail'), [GetExceptionMessage]), mbError, MB_YESNO, IDNO) = IDYES);
        end;
      finally
        DownloadPage.Hide;
      end;
    end;
  end;
end;

procedure CopyLang(const Code: String);
var
  Src, Dst: String;
begin
  Src := ExpandConstant('{tmp}\') + Code + '.traineddata';
  Dst := TessDir + '\tessdata\' + Code + '.traineddata';
  if FileExists(Src) and (not FileExists(Dst)) then
  begin
    ForceDirectories(TessDir + '\tessdata');
    FileCopy(Src, Dst, False);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  RC: Integer;
  F: String;
begin
  if CurStep = ssPostInstall then
  begin
    F := ExpandConstant('{tmp}\vc_redist.x64.exe');
    if NeedVC and FileExists(F) then
    begin
      WizardForm.StatusLabel.Caption := CustomMessage('InstallingVC');
      Exec(F, '/install /quiet /norestart', '', SW_HIDE, ewWaitUntilTerminated, RC);
    end;

    F := ExpandConstant('{tmp}\tesseract-setup.exe');
    if NeedTess and FileExists(F) then
    begin
      WizardForm.StatusLabel.Caption := CustomMessage('InstallingTess');
      Exec(F, '/S', '', SW_SHOW, ewWaitUntilTerminated, RC);
    end;

    CopyLang('ita');
    CopyLang('fra');
    CopyLang('spa');
    CopyLang('rus');
  end;
end;
