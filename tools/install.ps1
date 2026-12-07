# Power Monitor – встановлення та оновлення (запускається через install.bat)
# Архів можна розпакувати будь-куди: інсталятор сам скопіює програму в C:\PowerMonitor,
# зупинить старі копії, перенесе журнал і налаштування та оновить ярлики.
param([switch]$Admin, [string]$Port = "8765", [string]$Target = "C:\PowerMonitor")
$ErrorActionPreference = 'Stop'
$Src = (Split-Path -Parent $PSScriptRoot).TrimEnd('\')

function Step($n, $text) { Write-Host "[$n] $text" -ForegroundColor Cyan }
function Ok($text) { Write-Host "    $text" -ForegroundColor Green }
function Warn($text) { Write-Host "    $text" -ForegroundColor Yellow }
function Norm($p) { try { return [IO.Path]::GetFullPath($p).TrimEnd('\') } catch { return $null } }

# ---------- частина з правами адміністратора (сон, кришка, брандмауер)
if ($Admin) {
    try {
        # стара копія могла бути запущена від адміністратора – звичайні права її не зупинять
        Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*power_monitor.py*' } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        foreach ($c in @(Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue)) {
            $pr = Get-Process -Id $c.OwningProcess -ErrorAction SilentlyContinue
            if ($pr -and $pr.ProcessName -like 'python*') { Stop-Process -Id $pr.Id -Force -ErrorAction SilentlyContinue }
        }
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
Write-Host "    Power Monitor – встановлення / оновлення" -ForegroundColor Green
Write-Host "  ============================================" -ForegroundColor Green
Write-Host ""

try {
    $TargetFull = Norm $Target
    if (-not (Test-Path (Join-Path $Src 'power_monitor.py'))) { throw "Не знайдено power_monitor.py поруч з інсталятором ($Src)" }

    # ---------- 1. Python
    Step 1 "Шукаю Python 3.8+"
    $py = $null
    foreach ($cand in @(@('py', '-3'), @('python'))) {
        try {
            $exe = & $cand[0] $cand[1..9] -c "import sys; assert sys.version_info >= (3, 8); print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $exe -and (Test-Path $exe.Trim())) { $py = $exe.Trim(); break }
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

    # ---------- 2. Зупинка запущених копій і пошук старих встановлень
    Step 2 "Шукаю й зупиняю запущені копії програми"
    $oldDirs = New-Object System.Collections.ArrayList
    $procs = @(Get-CimInstance Win32_Process | Where-Object { $_.Name -match '^pythonw?\.exe$' -and $_.CommandLine -like '*power_monitor.py*' })
    foreach ($p in $procs) {
        if ($p.CommandLine -match '"([^"]*power_monitor\.py)"' -or $p.CommandLine -match '(\S*power_monitor\.py)') {
            [void]$oldDirs.Add((Split-Path $Matches[1]))
        }
        Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    }
    if ($procs.Count) { Start-Sleep -Seconds 2; Ok "зупинено копій: $($procs.Count)" } else { Ok "запущених копій немає" }

    $sh = New-Object -ComObject WScript.Shell
    $startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Power Monitor.lnk'
    $desktopLnk = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Моніторинг світла.lnk'
    foreach ($l in @($startupLnk, $desktopLnk)) {
        if (Test-Path $l) { $w = $sh.CreateShortcut($l).WorkingDirectory; if ($w) { [void]$oldDirs.Add($w) } }
    }
    $dl = Join-Path $env:USERPROFILE 'Downloads'
    if (Test-Path (Join-Path $dl 'power_monitor.py')) { [void]$oldDirs.Add($dl) }
    [void]$oldDirs.Add($Src)
    $oldDirs = @($oldDirs | ForEach-Object { Norm $_ } | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique)

    # ---------- 3. Копіювання програми в постійну папку
    Step 3 "Копіюю програму в $TargetFull"
    New-Item -ItemType Directory -Force -Path $TargetFull | Out-Null
    if ($Src -ne $TargetFull) {
        foreach ($item in @('power_monitor.py', 'tray_win.py', 'install.bat', 'uninstall.bat', 'README.md',
                            'CHANGELOG.md', 'config.example.json', 'web', 'tools', 'docs')) {
            $from = Join-Path $Src $item
            if (Test-Path $from) { Copy-Item -Path $from -Destination $TargetFull -Recurse -Force }
        }
        Ok "файли програми скопійовано"
    } else { Ok "програма вже в цій папці" }
    $Script = Join-Path $TargetFull 'power_monitor.py'

    # ---------- 4. Журнал і налаштування
    Step 4 "Перевіряю журнал і налаштування"
    $tLog = Join-Path $TargetFull 'data\intervals.csv'
    $cands = @($oldDirs | Where-Object { $_ -ne $TargetFull -and (Test-Path (Join-Path $_ 'data\intervals.csv')) } |
               Sort-Object { (Get-Item (Join-Path $_ 'data\intervals.csv')).LastWriteTime } -Descending)
    if (-not (Test-Path $tLog) -and $cands.Count) {
        Copy-Item -Path (Join-Path $cands[0] 'data') -Destination $TargetFull -Recurse -Force
        Ok "журнал перенесено з $($cands[0])"
    } elseif (Test-Path $tLog) {
        Ok "журнал уже на місці"
        if ($cands.Count -and (Get-Item (Join-Path $cands[0] 'data\intervals.csv')).LastWriteTime -gt (Get-Item $tLog).LastWriteTime) {
            Warn "у $($cands[0])\data є новіший журнал – залишаю поточний; за потреби перенесіть вручну"
        }
    } else { Ok "новий журнал буде створено при запуску" }
    $tCfg = Join-Path $TargetFull 'config.json'
    if (-not (Test-Path $tCfg)) {
        $c = @($oldDirs | Where-Object { $_ -ne $TargetFull -and (Test-Path (Join-Path $_ 'config.json')) })
        if ($c.Count) { Copy-Item (Join-Path $c[0] 'config.json') $tCfg -Force; Ok "налаштування перенесено з $($c[0])" }
    }
    if (Test-Path $tCfg) {
        try { $v = [string](Get-Content $tCfg -Raw -Encoding UTF8 | ConvertFrom-Json).web_port; if ($v) { $Port = $v } } catch {}
    }

    # ---------- 5. Вимкнення старих копій, щоб не запускалися випадково
    foreach ($d in $oldDirs) {
        if ($d -eq $TargetFull -or $d -eq $Src) { continue }
        $f = Join-Path $d 'power_monitor.py'
        if (Test-Path $f) {
            Remove-Item -Path "$f.old" -Force -ErrorAction SilentlyContinue
            Move-Item -Path $f -Destination "$f.old" -Force
            Warn "стару копію вимкнено: $f → power_monitor.py.old"
        }
    }

    # ---------- 6. Іконки та ярлики
    Step 5 "Оновлюю автозапуск і ярлик на робочому столі"
    & $py $Script --make-icons | Out-Null
    $icon = Join-Path $TargetFull 'data\icons\grid.ico'
    $lnk = $sh.CreateShortcut($startupLnk)
    $lnk.TargetPath = $pyw; $lnk.Arguments = "`"$Script`" --no-browser"; $lnk.WorkingDirectory = $TargetFull
    $lnk.IconLocation = $icon; $lnk.Description = 'Моніторинг світла'; $lnk.Save()
    $lnk = $sh.CreateShortcut($desktopLnk)
    $lnk.TargetPath = $pyw; $lnk.Arguments = "`"$Script`""; $lnk.WorkingDirectory = $TargetFull
    $lnk.IconLocation = $icon; $lnk.Description = 'Відкрити панель моніторингу світла'; $lnk.Save()
    Ok "ярлики ведуть у $TargetFull"

    # ---------- 7. Сон, кришка, брандмауер
    Step 6 "Вимикаю сон ноутбука і відкриваю порт $Port (з'явиться запит прав адміністратора)"
    try {
        $ps1 = Join-Path $TargetFull 'tools\install.ps1'
        $p = Start-Process powershell -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList `
            "-NoProfile -ExecutionPolicy Bypass -File `"$ps1`" -Admin -Port $Port"
        if ($p.ExitCode -eq 0) { Ok "сон вимкнено, закриття кришки нічого не робить, порт $Port відкрито" }
        else { Warn "не вдалося – налаштуйте сон і брандмауер вручну (див. README)" }
    } catch { Warn "права адміністратора не надано – сон і брандмауер налаштуйте вручну (див. README)" }

    # ---------- 8. Запуск
    Step 7 "Запускаю моніторинг"
    Start-Process -FilePath $pyw -ArgumentList "`"$Script`"" -WorkingDirectory $TargetFull
    Ok "панель відкриється за кілька секунд, значок – у треї біля годинника"
    Write-Host ""
    Write-Host "  Готово! Програма: $TargetFull" -ForegroundColor Green
    Write-Host "  Панель: http://127.0.0.1:$Port  (з інших ПК: http://<IP-ноутбука>:$Port)" -ForegroundColor Green
    if ($Src -ne $TargetFull) { Write-Host "  Розпаковану папку $Src тепер можна видалити." -ForegroundColor Green }
    Write-Host "  Нагадування: зарядка ноутбука – у звичайну розетку, НЕ в EcoFlow/ДБЖ." -ForegroundColor Yellow
} catch {
    Write-Host ""
    Write-Host "  Помилка: $_" -ForegroundColor Red
}
Write-Host ""
Read-Host "Натисніть Enter, щоб закрити"
