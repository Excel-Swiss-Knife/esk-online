# Prova l'installatore su un Windows vero (CI), da un utente standard creato apposta e senza privilegi di amministratore:
# installa, reinstalla, prova un download fallito, controlla che il catalogo sia leggibile dal percorso che userà Excel, disinstalla.
param([Parameter(Mandatory)][string]$Installer)
$ErrorActionPreference = "Stop"
$name = "ESK Online DEV"
$manifestId = "4969434b-5a1c-476f-90e1-fb490688dfda"
$catalog = "{B1E5C0A4-7D0B-4C55-9E0E-3A6F5D1C2E72}"
$work = "C:\esk-prova"

New-Item $work -ItemType Directory -Force | Out-Null
icacls $work /grant "*S-1-5-32-545:(OI)(CI)M" | Out-Null
Copy-Item $Installer "$work\installa.cmd"
(Get-Content $Installer -Raw).Replace("/manifest.xml", "/non-esiste.xml") | Set-Content "$work\rotto.cmd" -NoNewline -Encoding ascii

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
  `$key = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$catalog"
  `$dev = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
  `$app = "`$env:LOCALAPPDATA\$name"
  `$old = "`$env:LOCALAPPDATA\ExcelSwissKnife\dev"
  `$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  Assert (-not `$admin) "l'utente di prova non e' amministratore"
  # Resti del vecchio .cmd e un altro add-in, che non va toccato
  New-Item `$dev -Force | Out-Null
  Set-ItemProperty `$dev -Name "$manifestId" -Value "`$old\manifest.xml"
  Set-ItemProperty `$dev -Name "altro-addin" -Value "C:\altro.xml"
  `$public = `$key.Replace("2E72", "2E71")
  New-Item `$public -Force | Out-Null
  Set-ItemProperty `$public -Name "Url" -Value "\\localhost\C`$\pubblica"
  New-Item `$old -ItemType Directory -Force | Out-Null
  Set-Content "`$old\manifest.xml" "vecchio"

  foreach (`$volta in "installazione", "reinstallazione") {
    Add-Content `$log (& "$work\installa.cmd" /installa)
    Assert (`$LASTEXITCODE -eq 0) "`$volta riuscita"
  }
  Add-Content `$log (& "$work\rotto.cmd" /installa 2>`$null)
  Assert (`$LASTEXITCODE -eq 1) "un download fallito viene segnalato"
  `$url = (Get-ItemProperty `$key).Url
  Add-Content `$log "catalogo: `$url"
  Assert ((Get-ItemProperty `$key).Id -eq "$catalog" -and (Get-ItemProperty `$key).Flags -eq 1) "il catalogo e' registrato"
  Assert (`$url.StartsWith("\\")) "il catalogo e' un percorso di rete"
  `$xml = [xml](Get-Content -LiteralPath "`$url\manifest.xml" -Raw)
  Assert (`$xml.OfficeApp.Id -eq "$manifestId") "il manifest si legge dal catalogo"
  Assert (@(Get-ChildItem -LiteralPath `$url).Count -eq 1) "nel catalogo c'e' solo il manifest"
  Assert (-not (Get-ItemProperty `$dev)."$manifestId") "la vecchia registrazione e' sparita"
  Assert (-not (Test-Path "`$env:LOCALAPPDATA\ExcelSwissKnife")) "la vecchia cartella e' sparita"

  `$wef = "`$env:LOCALAPPDATA\Microsoft\Office\16.0\Wef"
  New-Item "`$wef\webview2\prova" -ItemType Directory -Force | Out-Null
  Set-Content "`$wef\webview2\prova\vecchio.txt" "vecchio"
  Set-Content "`$wef\..\altro.txt" "altro"
  Add-Content `$log (& "$work\installa.cmd" /ripara)
  Assert (`$LASTEXITCODE -eq 0 -and -not (Test-Path `$wef)) "la riparazione svuota la memoria dei componenti"
  Assert (Test-Path "`$wef\..\altro.txt") "il resto di Office e' intatto"
  Assert ((Test-Path `$key) -and (Test-Path "`$app\manifest.xml")) "dopo la riparazione e' ancora collegato"
  Add-Content `$log (& "$work\installa.cmd" /disinstalla)
  Assert (`$LASTEXITCODE -eq 0) "rimozione riuscita"
  Assert (-not (Test-Path `$key)) "rimuovendo il catalogo sparisce"
  Assert (-not (Test-Path `$app)) "rimuovendo la cartella sparisce"
  Assert ((Get-ItemProperty `$dev)."altro-addin" -eq "C:\altro.xml") "gli altri add-in sono intatti"
  Assert ((Get-ItemProperty `$public).Url -eq "\\localhost\C`$\pubblica") "la versione pubblica e' intatta"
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
