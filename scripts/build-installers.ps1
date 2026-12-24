# Compila con Inno Setup gli installatori preparati da `npm run manifest` (una cartella per versione) e li copia in $OutDir.
param([Parameter(Mandatory)][string]$BuildDir, [Parameter(Mandatory)][string]$OutDir)
$ErrorActionPreference = "Stop"
$iscc = "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe"
if (-not (Test-Path $iscc)) { choco install innosetup --no-progress -y | Out-Null }
New-Item $OutDir -ItemType Directory -Force | Out-Null
Get-ChildItem $BuildDir -Recurse -Filter installer.iss | ForEach-Object {
  & $iscc /Q $_.FullName
  if ($LASTEXITCODE) { throw "Compilazione non riuscita: $($_.FullName)" }
  Copy-Item (Join-Path $_.DirectoryName "*.exe") $OutDir
}
Get-ChildItem $OutDir
