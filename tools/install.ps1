# Power Monitor – встановлення (запускається через install.bat)
param([switch]$Admin, [string]$Port = "8765")
$ErrorActionPreference = 'Stop'
$App = Split-Path -Parent $PSScriptRoot
$Script = Join-Path $App 'power_monitor.py'

function Step($n, $text) { Write-Host "[$n] $text" -ForegroundColor Cyan }
function Ok($text) { Write-Host "    $text" -ForegroundColor Green }
function Warn($text) { Write-Host "    $text" -ForegroundColor Yellow }

# ---------- частина з правами адміністратора (сон, кришка, брандмауер)
if ($Admin) {
    try {
        powercfg /change standby-timeout-ac 0 | Out-Null
        powercfg /change standby-timeout-dc 0 | Out-Null
        powercfg /change hibernate-timeout-ac 0 | Out-Null
        powercfg /change hibernate-timeout-dc 0 | Out-Null
        powercfg /setacvalueindex SCHEME_CURRENT SUB_BUTTONS LIDACTION 0 | Out-Null
        powercfg /setdcvalueindex SCHEME_CURRENT SUB_BUTTONS LIDACTION 0 | Out-Null
        powercfg /setactive SCHEME_CURRENT | Out-Null
        netsh advfirewall firewall delete rule name="Power Monitor" | Out-Null
        netsh advfirewall firewall add rule name="Power Monitor" dir=in action=allow protocol=TCP localport=$Port profile=domain,private | Out-Null
        exit 0
    } catch { Write-Host $_ -ForegroundColor Red; Start-Sleep 5; exit 1 }
}

Write-Host ""
Write-Host "  ============================================" -ForegroundColor Green
Write-Host "    Power Monitor – встановлення" -ForegroundColor Green
Write-Host "  ============================================" -ForegroundColor Green
Write-Host ""

try {
    # ---------- 1. Python
    Step 1 "Шукаю Python 3.8+"
    $py = $null
    foreach ($cand in @(@('py', '-3'), @('python'))) {
        try {
            $exe = & $cand[0] $cand[1..9] -c "import sys; assert sys.version_info >= (3, 8); print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $exe -and (Test-Path $exe)) { $py = $exe.Trim(); break }
        } catch {}
    }
    if (-not $py) {
        Warn "Python не знайдено. Встановіть Python 3 з https://www.python.org/downloads/"
        Warn "і поставте галочку «Add python.exe to PATH». Потім запустіть install.bat ще раз."
        Start-Process "https://www.python.org/downloads/"
        throw "Python не встановлено"
    }
    $pyw = Join-Path (Split-Path $py) 'pythonw.exe'
    if (-not (Test-Path $pyw)) { $pyw = $py }
    Ok $py

    # ---------- 2. Іконки та конфіг
    Step 2 "Створюю іконки"
    & $py $Script --make-icons | Out-Null
    $icon = Join-Path $App 'data\icons\grid.ico'
    $cfgPath = Join-Path $App 'config.json'
    if (Test-Path $cfgPath) {
        try { $Port = [string](Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json).web_port } catch {}
        if (-not $Port) { $Port = "8765" }
    }
    Ok "готово"

    # ---------- 3. Ярлики
    Step 3 "Додаю в автозапуск і на робочий стіл"
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) 'Power Monitor.lnk'))
    $lnk.TargetPath = $pyw; $lnk.Arguments = "`"$Script`" --no-browser"; $lnk.WorkingDirectory = $App
    $lnk.IconLocation = $icon; $lnk.Description = 'Моніторинг світла'; $lnk.Save()
    $lnk = $sh.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Моніторинг світла.lnk'))
    $lnk.TargetPath = $pyw; $lnk.Arguments = "`"$Script`""; $lnk.WorkingDirectory = $App
    $lnk.IconLocation = $icon; $lnk.Description = 'Відкрити панель моніторингу світла'; $lnk.Save()
    Ok "автозапуск + ярлик «Моніторинг світла» на робочому столі"

    # ---------- 4. Сон, кришка, брандмауер (потрібні права адміністратора)
    Step 4 "Вимикаю сон ноутбука і відкриваю порт $Port (з'явиться запит прав адміністратора)"
    try {
        $p = Start-Process powershell -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList `
            "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Admin -Port $Port"
        if ($p.ExitCode -eq 0) { Ok "сон і гібернацію вимкнено, закриття кришки нічого не робить, порт $Port відкрито (доменна/приватна мережа)" }
        else { Warn "не вдалося – налаштуйте сон і брандмауер вручну (див. README)" }
    } catch { Warn "права адміністратора не надано – сон і брандмауер налаштуйте вручну (див. README)" }

    # ---------- 5. Запуск
    Step 5 "Запускаю моніторинг"
    Start-Process -FilePath $pyw -ArgumentList "`"$Script`"" -WorkingDirectory $App
    Ok "панель відкриється за кілька секунд, значок – у треї біля годинника"
    Write-Host ""
    Write-Host "  Готово! Панель: http://127.0.0.1:$Port  (з інших ПК: http://<IP-ноутбука>:$Port)" -ForegroundColor Green
    Write-Host "  Не забудьте: зарядка ноутбука – у звичайну розетку, НЕ в EcoFlow/ДБЖ." -ForegroundColor Yellow
} catch {
    Write-Host ""
    Write-Host "  Помилка: $_" -ForegroundColor Red
}
Write-Host ""
Read-Host "Натисніть Enter, щоб закрити"
