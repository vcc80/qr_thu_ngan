$ErrorActionPreference = 'Stop'
try {
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]3072 } catch {}
  $D = Join-Path $env:APPDATA 'QRTheoDoi'; New-Item -ItemType Directory -Force $D | Out-Null
  $base = $env:QR_BASE.TrimEnd('/') + '/'
  $exe = Join-Path $D 'AutoHotkey64.exe'
  if (!(Test-Path $exe)) {
    try { Invoke-WebRequest ($base + 'AutoHotkey64.exe') -OutFile $exe -UseBasicParsing } catch {}
  }
  if (!(Test-Path $exe)) {
    $pf = Join-Path $env:ProgramFiles 'AutoHotkey\v2\AutoHotkey64.exe'
    if (Test-Path $pf) { Copy-Item $pf $exe -Force }
  }
  if (!(Test-Path $exe)) {
    $z = Join-Path $env:TEMP 'ahk-v2.zip'; $x = Join-Path $env:TEMP 'ahk-v2'
    Invoke-WebRequest 'https://www.autohotkey.com/download/ahk-v2.zip' -OutFile $z -UseBasicParsing
    Expand-Archive $z $x -Force
    Copy-Item (Join-Path $x 'AutoHotkey64.exe') $exe -Force
  }
  if (!(Test-Path $exe)) { throw 'Khong cai duoc AutoHotkey64.exe' }
  $tmp = Join-Path $D 'tpl.ahk'
  Invoke-WebRequest ($base + 'ghi_quy_trinh.ahk') -OutFile $tmp -UseBasicParsing
  $t = [IO.File]::ReadAllText($tmp, [Text.Encoding]::UTF8)
  $t = $t.Replace('{{URL}}', $env:QR_URL).Replace('{{KEY}}', $env:QR_KEY).Replace('{{CN}}', ($env:QR_CN)).Replace('{{AN}}', (@{$true='1';$false=''}[$env:QR_AN -eq '1']))
  $ahk = Join-Path $D 'GhiNhanThaoTac.ahk'
  [IO.File]::WriteAllText($ahk, $t, (New-Object Text.UTF8Encoding $true)); Remove-Item $tmp
  $lnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'GhiNhanThaoTac.lnk'
  $sc = (New-Object -ComObject WScript.Shell).CreateShortcut($lnk)
  $sc.TargetPath = $exe; $sc.Arguments = '"' + $ahk + '"'; $sc.WorkingDirectory = $D; $sc.Save()
  Get-CimInstance Win32_Process -Filter "Name='AutoHotkey64.exe'" | Where-Object { $_.CommandLine -like '*GhiNhanThaoTac.ahk*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
  Start-Process $exe -ArgumentList ('"' + $ahk + '"')
} catch {
  Write-Host ('Loi: ' + $_.Exception.Message) -ForegroundColor Red
}
Read-Host 'Press enter to exit'
