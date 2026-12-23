# Prova l'installatore pubblico su un Windows vero (CI): installa, aggiorna, fallisce senza danni, disinstalla.
# Scarica il manifest dal sito pubblicato. Uso: scripts/test-installer.ps1 dist/installa-esk-online.cmd
param([Parameter(Mandatory)][string]$Installer)
$ErrorActionPreference = "Stop"
$id = "4969434b-5a1c-476f-90e1-fb490688dfd8"
$key = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
$file = "$env:LOCALAPPDATA\ExcelSwissKnife\prod\manifest.xml"

function Run([string]$script, [string]$arg, [int]$expected) {
  & cmd.exe /d /c "`"$script`" $arg"
  if ($LASTEXITCODE -ne $expected) { throw "$arg : codice $LASTEXITCODE invece di $expected" }
}
function Assert([bool]$ok, [string]$what) { if (-not $ok) { throw "Fallito: $what" }; Write-Host "ok - $what" }
function Registered { (Get-ItemProperty $key -ErrorAction SilentlyContinue).$id }

$script = (Resolve-Path $Installer).Path
# Un altro add-in già registrato non va toccato
New-Item $key -Force | Out-Null
Set-ItemProperty $key -Name "altro-addin" -Value "C:\altro.xml"

Run $script "/installa" 0
Assert ((Registered) -eq $file) "il registro indica il manifest"
Assert (([xml](Get-Content $file -Raw)).OfficeApp.Id -eq $id) "il manifest scaricato e' quello giusto"

Set-Content $file "vecchio"
Run $script "/installa" 0
Assert (([xml](Get-Content $file -Raw)).OfficeApp.Id -eq $id) "rilanciandolo si aggiorna"

$broken = Join-Path $env:TEMP "installa-rotto.cmd"
(Get-Content $script -Raw).Replace("/esk-online/manifest.xml", "/esk-online/non-esiste.xml") | Set-Content $broken -NoNewline
Run $broken "/installa" 1
Assert (([xml](Get-Content $file -Raw)).OfficeApp.Id -eq $id) "se il download fallisce resta la versione installata"

Run $script "/disinstalla" 0
Assert (-not (Registered)) "la voce di registro e' sparita"
Assert (-not (Test-Path "$env:LOCALAPPDATA\ExcelSwissKnife")) "le cartelle sono sparite"
Assert ((Get-ItemProperty $key)."altro-addin" -eq "C:\altro.xml") "gli altri add-in sono intatti"
Run $script "/disinstalla" 0
Assert $true "disinstallare due volte non da' errore"
Remove-ItemProperty $key -Name "altro-addin"
