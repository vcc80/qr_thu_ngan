# Go bo chuong trinh ghi nhan thao tac
$D = Join-Path $env:APPDATA 'QRTheoDoi'
Get-CimInstance Win32_Process -Filter "Name='AutoHotkey64.exe'" | Where-Object { $_.CommandLine -like '*GhiNhanThaoTac.ahk*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) 'GhiNhanThaoTac.lnk') -ErrorAction SilentlyContinue
Remove-Item $D -Recurse -Force -ErrorAction SilentlyContinue
Write-Host 'Da go bo chuong trinh ghi nhan.' -ForegroundColor Green
