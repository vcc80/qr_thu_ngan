# Cài chương trình ghi nhận thao tác (dùng với lệnh PowerShell một dòng)
# Biến môi trường cần có trước khi chạy: QR_URL, QR_KEY, QR_CN (tùy chọn), QR_BASE, QR_AN (1=ẩn khay)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$D = Join-Path $env:APPDATA 'QRTheoDoi'; New-Item -ItemType Directory -Force $D | Out-Null
$base = $env:QR_BASE.TrimEnd('/') + '/'
$exe = Join-Path $D 'AutoHotkey64.exe'
Write-Host 'Tai AutoHotkey v2...'
try { Invoke-WebRequest ($base + 'AutoHotkey64.exe') -OutFile $exe -UseBasicParsing }
catch {
  $pf = Join-Path $env:ProgramFiles 'AutoHotkey\v2\AutoHotkey64.exe'
  if (Test-Path $pf) { Copy-Item $pf $exe -Force } else { throw 'Khong tai duoc AutoHotkey64.exe' }
}
Write-Host 'Tai chuong trinh ghi nhan...'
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
Write-Host 'XONG. Chuong trinh dang chay ngam va tu chay khi bat may.' -ForegroundColor Green
