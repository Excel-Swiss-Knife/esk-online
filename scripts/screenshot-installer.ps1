# Fotografa le pagine della procedura guidata (CI), per controllare che i testi ci stiano.
param([Parameter(Mandatory)][string]$Setup, [Parameter(Mandatory)][string]$OutDir)
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
New-Item $OutDir -ItemType Directory -Force | Out-Null
$shell = New-Object -ComObject WScript.Shell
Start-Process $Setup
foreach ($page in "1-benvenuto", "2-pronto", "3-fine") {
  Start-Sleep 6
  $b = [Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object Drawing.Bitmap $b.Width, $b.Height
  [Drawing.Graphics]::FromImage($bmp).CopyFromScreen($b.Location, [Drawing.Point]::Empty, $b.Size)
  $bmp.Save((Join-Path (Resolve-Path $OutDir) "$page.png"))
  $shell.AppActivate("Installazione di ESK Online DEV") | Out-Null
  $shell.SendKeys("{ENTER}")
}
