# Power Monitor – видалення з автозапуску (дані в папці data залишаються)
param([switch]$Admin)
if ($Admin) { netsh advfirewall firewall delete rule name="Power Monitor" | Out-Null; exit 0 }
$App = Split-Path -Parent $PSScriptRoot
Write-Host "Зупиняю програму..." -ForegroundColor Cyan
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe' OR Name='python.exe'" |
    Where-Object { $_.CommandLine -like '*power_monitor.py*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Write-Host "Прибираю ярлики..." -ForegroundColor Cyan
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) 'Power Monitor.lnk') -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath('Desktop')) 'Моніторинг світла.lnk') -ErrorAction SilentlyContinue
Write-Host "Закриваю порт у брандмауері (запит прав адміністратора)..." -ForegroundColor Cyan
try { Start-Process powershell -Verb RunAs -Wait -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Admin" } catch {}
Write-Host ""
Write-Host "Готово. Журнал і налаштування залишились у папці: $App" -ForegroundColor Green
Write-Host "Налаштування сну ноутбука не змінювались – за потреби поверніть їх у Параметрах Windows." -ForegroundColor Yellow
Read-Host "Натисніть Enter, щоб закрити"
