Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$shell = New-Object -ComObject WScript.Shell
function Shot($n) {
  $b = [Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object Drawing.Bitmap $b.Width, $b.Height
  [Drawing.Graphics]::FromImage($bmp).CopyFromScreen($b.Location, [Drawing.Point]::Empty, $b.Size)
  $m = New-Object IO.MemoryStream; $bmp.Save($m, [Drawing.Imaging.ImageFormat]::Jpeg)
  Write-Host "IMG $n.jpg"; $s = [Convert]::ToBase64String($m.ToArray())
  for ($i = 0; $i -lt $s.Length; $i += 4000) { Write-Host ("B64 " + $s.Substring($i, [Math]::Min(4000, $s.Length - $i))) }
}
function Key($k) { $shell.AppActivate("ESK Online DEV per Excel") | Out-Null; Start-Sleep 1; $shell.SendKeys($k) }
$f = (Resolve-Path dist/installa-esk-online-dev.cmd).Path
& cmd.exe /c "$((Resolve-Path dist/installa-esk-online.cmd).Path) /installa" | Out-Null
Start-Process conhost.exe "cmd.exe /c `"$f`""; Start-Sleep 5; Shot "c1"
Key "s"; Start-Sleep 9; Shot "c2"; Key " "; Start-Sleep 2
Start-Process conhost.exe "cmd.exe /c `"$f`""; Start-Sleep 5; Shot "c3"
