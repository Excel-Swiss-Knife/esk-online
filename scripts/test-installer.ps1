# Prova l'installatore su un Windows vero (CI), da un utente standard creato apposta e senza privilegi di amministratore:
# installa la versione pubblica (installatore in inglese) e la DEV (in italiano) una dopo l'altra, prova un download fallito, controlla che il catalogo sia leggibile dal percorso
# che userà Excel, ripara e rimuove. Le due versioni devono stare sempre nello stesso catalogo, senza disturbarsi.
param([Parameter(Mandatory)][string]$Dev, [Parameter(Mandatory)][string]$Public)
$ErrorActionPreference = "Stop"
$devId = "4969434b-5a1c-476f-90e1-fb490688dfda"
$publicId = "4969434b-5a1c-476f-90e1-fb490688dfd8"
$catalog = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E71}"
$work = "C:\esk-prova"

New-Item $work -ItemType Directory -Force | Out-Null
icacls $work /grant "*S-1-5-32-545:(OI)(CI)M" | Out-Null
Copy-Item $Dev "$work\dev.cmd"
Copy-Item $Public "$work\pubblica.cmd"
(Get-Content $Dev -Raw).Replace("/manifest.xml", "/non-esiste.xml") | Set-Content "$work\rotto.cmd" -NoNewline -Encoding ascii

@"
`$ErrorActionPreference = "Continue"
`$log = "$work\esito.txt"
function Assert([bool]`$ok, [string]`$what) { if (-not `$ok) { throw "Fallito: `$what" }; Add-Content `$log "ok - `$what" }
try {
  # Le variabili arrivano dal processo che ha lanciato lo script: vanno riportate all'utente di prova
  `$sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
  `$env:USERPROFILE = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\`$sid").ProfileImagePath
  `$env:LOCALAPPDATA = "`$env:USERPROFILE\AppData\Local"
  `$env:APPDATA = "`$env:USERPROFILE\AppData\Roaming"
  `$env:TEMP = `$env:TMP = "`$env:LOCALAPPDATA\Temp"
  New-Item `$env:TEMP -ItemType Directory -Force | Out-Null
  `$catalogs = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs"
  `$key = "`$catalogs\$catalog"
  `$devKey = `$key.Replace("2E71", "2E72")
  `$developer = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
  `$app = "`$env:LOCALAPPDATA\ESK Neo"
  `$online = "`$env:LOCALAPPDATA\ESK Online"
  `$old = "`$env:LOCALAPPDATA\ExcelSwissKnife\dev"
  function Run([string]`$file, [string]`$option) {
    `$out = & "$work\`$file.cmd" `$option 2>`$null
    Add-Content `$log `$out
    Assert (`$LASTEXITCODE -eq 0) "`$file `$option riuscito"
    `$script:output = `$out -join "`n"
  }
  # Che cosa c'è nel catalogo, letto dal percorso che usa Excel
  function Installed {
    if (-not (Test-Path `$key)) { return "" }
    `$ids = Get-ChildItem -LiteralPath (Get-ItemProperty `$key).Url | ForEach-Object { ([xml](Get-Content -LiteralPath `$_.FullName -Raw)).OfficeApp.Id }
    (`$ids | Sort-Object) -join " "
  }
  `$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  Assert (-not `$admin) "l'utente di prova non e' amministratore"

  # Resti dei vecchi installatori, più un add-in e un catalogo altrui che non vanno toccati
  New-Item `$developer -Force | Out-Null
  Set-ItemProperty `$developer -Name "$devId" -Value "`$old\manifest.xml"
  Set-ItemProperty `$developer -Name "altro-addin" -Value "C:\altro.xml"
  New-Item `$old -ItemType Directory -Force | Out-Null
  Set-Content "`$old\manifest.xml" "vecchio"
  New-Item `$devKey -Force | Out-Null
  Set-ItemProperty `$devKey -Name "Url" -Value "\\localhost\C`$\vecchia-dev"
  New-Item "`$online DEV" -ItemType Directory -Force | Out-Null
  Set-Content "`$online DEV\manifest.xml" "<OfficeApp><Id>$devId</Id></OfficeApp>"

  Run "pubblica" "/installa"
  Assert ((Installed) -eq "$publicId $devId") "la pubblica si aggiunge alla vecchia DEV, che passa nel catalogo comune"
  Assert (-not (Test-Path `$devKey) -and -not (Test-Path "`$online DEV")) "il vecchio catalogo DEV e' sparito"
  Assert (@(Get-ChildItem `$catalogs).Count -eq 1) "c'e' un solo catalogo"
  Assert ((Get-ItemProperty `$key).Id -eq "$catalog" -and (Get-ItemProperty `$key).Flags -eq 1) "il catalogo e' registrato"
  Assert ((Get-ItemProperty `$key).Url.StartsWith("\\")) "il catalogo e' un percorso di rete"
  Assert (`$output -notmatch "Attenzione|Warning") "nessun avviso su altre cartelle"

  Run "dev" "/installa"
  Run "dev" "/installa"
  Assert ((Installed) -eq "$publicId $devId") "aggiungendo la DEV la pubblica resta"
  Assert (-not (Get-ItemProperty `$developer)."$devId") "la vecchia registrazione e' sparita"
  Assert (-not (Test-Path "`$env:LOCALAPPDATA\ExcelSwissKnife")) "la vecchia cartella e' sparita"

  Add-Content `$log (& "$work\rotto.cmd" /installa 2>`$null)
  Assert (`$LASTEXITCODE -eq 1) "un download fallito viene segnalato"
  Assert ((Installed) -eq "$publicId $devId") "un download fallito non cambia nulla"

  `$wef = "`$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef"
  New-Item "`$wef\webview2\prova" -ItemType Directory -Force | Out-Null
  Set-Content "`$wef\webview2\prova\vecchio.txt" "vecchio"
  Set-Content "`$wef\..\altro.txt" "altro"
  Run "dev" "/ripara"
  Assert (-not (Test-Path `$wef)) "la riparazione svuota la memoria dei componenti"
  Assert (Test-Path "`$wef\..\altro.txt") "il resto di Office e' intatto"
  Assert ((Installed) -eq "$publicId $devId") "dopo la riparazione ci sono ancora entrambe"

  New-Item "`$wef\prova" -ItemType Directory -Force | Out-Null
  Run "dev" "/disinstalla"
  Assert ((Installed) -eq "$publicId") "rimuovendo la DEV resta la pubblica"
  Assert (-not (Test-Path `$wef)) "anche la rimozione svuota la memoria, altrimenti Excel mostra un componente fantasma"
  Assert (`$output.Contains("ESK Neo resta installato")) "la rimozione dice di riaggiungere l'altra versione"
  New-Item "`$catalogs\altrui" -Force | Out-Null
  Set-ItemProperty "`$catalogs\altrui" -Name "Url" -Value "\\server\altri componenti"
  Run "dev" "/installa"
  Assert (`$output.Contains("\\server\altri componenti")) "un'altra cartella condivisa viene segnalata"
  Run "pubblica" "/disinstalla"
  Assert ((Installed) -eq "$devId") "rimuovendo la pubblica resta la DEV"
  Run "dev" "/disinstalla"
  Assert (-not (Test-Path `$key)) "rimuovendo entrambe il catalogo sparisce"
  Assert (-not (Test-Path `$app)) "rimuovendo entrambe la cartella sparisce"
  Assert ((Get-ItemProperty "`$catalogs\altrui").Url -eq "\\server\altri componenti") "il catalogo altrui e' intatto"
  Assert ((Get-ItemProperty `$developer)."altro-addin" -eq "C:\altro.xml") "gli altri add-in sono intatti"

  # Fino alla 0.9.0 il programma si chiamava ESK Online: le due versioni installate allora passano nella cartella nuova
  function OldName {
    New-Item `$online -ItemType Directory -Force | Out-Null
    Set-Content "`$online\manifest.xml" "<OfficeApp><Id>$publicId</Id></OfficeApp>"
    Set-Content "`$online\manifest-dev.xml" "<OfficeApp><Id>$devId</Id></OfficeApp>"
    New-Item `$key -Force | Out-Null
    Set-ItemProperty `$key -Name "Url" -Value ("\\localhost\" + `$online.Replace(":", "`$"))
  }
  OldName
  Run "dev" "/ripara"
  Assert ((Installed) -eq "$publicId $devId") "dal vecchio nome passano entrambe le versioni"
  Assert ((Get-ItemProperty `$key).Url.EndsWith("\ESK Neo")) "il catalogo indica la cartella nuova"
  Assert (-not (Test-Path `$online)) "la cartella con il vecchio nome e' sparita"
  Run "dev" "/disinstalla"
  Run "pubblica" "/disinstalla"
  OldName
  Run "dev" "/disinstalla"
  Assert ((Installed) -eq "$publicId") "rimuovendo la DEV dal vecchio nome resta la pubblica"
  Run "pubblica" "/disinstalla"
  Assert (-not (Test-Path `$key) -and -not (Test-Path `$app) -and -not (Test-Path `$online)) "non resta nulla nemmeno del vecchio nome"
  Add-Content `$log "FINE"
} catch { Add-Content `$log "ERRORE `$_" }
"@ | Set-Content "$work\prova.ps1" -Encoding utf8BOM

$password = ConvertTo-SecureString ("Esk!" + [guid]::NewGuid().ToString("N")) -AsPlainText -Force
New-LocalUser "esk-prova" -Password $password | Out-Null
Add-LocalGroupMember -Group "Users" -Member "esk-prova"
$credential = [pscredential]::new("$env:COMPUTERNAME\esk-prova", $password)
Start-Process powershell.exe "-NoProfile -ExecutionPolicy Bypass -File $work\prova.ps1" -Credential $credential -LoadUserProfile -WorkingDirectory $work -Wait

$result = Get-Content "$work\esito.txt"
$result
if ($result[-1] -ne "FINE") { throw "Prova dell'installatore non superata" }
