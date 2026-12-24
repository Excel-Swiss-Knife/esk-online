; Installatore di ESK Online per Excel su Windows (Inno Setup 6).
; `npm run manifest` prepara installer\build\prod e installer\build\dev (con config.iss); poi: ISCC installer\build\prod\installer.iss
;
; Lavora solo per l'utente corrente, senza privilegi di amministratore:
;  1. copia il manifest in %LOCALAPPDATA%\Programs\<nome>\catalogo
;  2. registra quella cartella in Excel come catalogo attendibile di componenti aggiuntivi
; Excel accetta come catalogo solo un percorso di rete, quindi la cartella si indica come \\localhost\C$\...: è la condivisione
; predefinita di Windows, che dallo stesso PC si usa con i permessi normali dell'utente. Non si crea nessuna nuova condivisione.
; Non si usa la chiave WEF\Developer: da settembre 2026 la scheda non torna al riavvio (OfficeDev/office-js#6973).

#include "config.iss"
#define CatalogKey "Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{{" + CatalogId + "}"

[Setup]
AppId={{{#CatalogId}}
AppName={#Name}
AppVersion={#Version}
AppVerName={#Name} {#Version}
AppPublisher=Excel Swiss Knife
AppPublisherURL=https://www.excelswissknife.com
AppSupportURL=https://github.com/Excel-Swiss-Knife/esk-online
VersionInfoVersion={#Version}
VersionInfoDescription=Installazione di {#Name}
DefaultDirName={localappdata}\Programs\{#Name}
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=no
PrivilegesRequired=lowest
MinVersion=10.0
WizardStyle=modern
SetupIconFile=esk.ico
UninstallDisplayIcon={app}\esk.ico
OutputDir=.
OutputBaseFilename={#OutputName}

[Languages]
Name: "it"; MessagesFile: "compiler:Languages\Italian.isl"

[Messages]
it.WelcomeLabel2=Verrà installato [name/ver] per Excel, solo per il tuo utente di Windows.%n%nNon servono privilegi di amministratore. Prima di continuare chiudi tutte le finestre di Excel.
it.FinishedHeadingLabel=Ultimo passaggio, in Excel
it.FinishedLabelNoIcons=Da fare una volta sola:%n%n1.  Apri Excel e una cartella di lavoro.%n2.  Home > Componenti aggiuntivi > Altri componenti aggiuntivi.%n3.  Scegli CARTELLA CONDIVISA, poi [name] e Aggiungi.

[Files]
Source: "manifest.xml"; DestDir: "{app}\catalogo"; Flags: ignoreversion
Source: "esk.ico"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
Root: HKCU; Subkey: "{#CatalogKey}"; ValueType: string; ValueName: "Id"; ValueData: "{{{#CatalogId}}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#CatalogKey}"; ValueType: string; ValueName: "Url"; ValueData: "{code:CatalogUrl}"
Root: HKCU; Subkey: "{#CatalogKey}"; ValueType: dword; ValueName: "Flags"; ValueData: "1"
; Toglie la registrazione fatta dal vecchio installa-esk-online.cmd (0.3.2)
Root: HKCU; Subkey: "Software\Microsoft\Office\16.0\WEF\Developer"; ValueType: none; ValueName: "{#ManifestId}"; Flags: deletevalue

[InstallDelete]
Type: files; Name: "{localappdata}\ExcelSwissKnife\{#Channel}\manifest.xml"
Type: dirifempty; Name: "{localappdata}\ExcelSwissKnife\{#Channel}"
Type: dirifempty; Name: "{localappdata}\ExcelSwissKnife"

[Code]
{ C:\Users\... diventa \\localhost\C$\Users\... ; un percorso già di rete (profili aziendali) resta com'è. }
function ToUnc(Path: String): String;
begin
  if Copy(Path, 2, 1) = ':' then
    Result := '\\localhost\' + Copy(Path, 1, 1) + '$' + Copy(Path, 3, Length(Path))
  else
    Result := Path;
end;

function CatalogUrl(Param: String): String;
begin
  Result := ToUnc(ExpandConstant('{app}\catalogo'));
end;

{ Alcuni PC aziendali disattivano la condivisione predefinita: meglio dirlo prima di installare qualcosa che non funzionerebbe. }
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  if not DirExists(ToUnc(ExpandConstant('{localappdata}'))) then
    Result := 'Questo PC non permette a Excel di leggere il componente aggiuntivo dal disco locale (condivisione C$ disattivata). ' +
      'È una regola frequente sui PC aziendali: chiedi al reparto IT, oppure usa ESK Online in Excel sul web.';
end;
