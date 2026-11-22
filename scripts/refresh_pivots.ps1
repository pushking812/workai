<#
.SYNOPSIS
  Обновляет в собранных книгах только модель данных и кэш сводной; query-таблицы не пересчитываются.

.DESCRIPTION
  Строки листов-результатов пишет Python (паритет с Power Query сверен), поэтому пересчёт
  query-таблиц не нужен. Не считает Python только кэш сводной: он живёт в движке модели
  (`xl/model/item.data`), и обновить его может лишь Excel. Скрипт открывает книгу в своём
  скрытом Excel, обновляет модельные соединения и кэши сводных, сохраняет и закрывает.
  Таблицы-запросы, .pq и сами запросы остаются как есть.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File scripts\refresh_pivots.ps1 -Books "C:\q\ВОР+СО_1.xlsx"

  Коды выхода: 0 — всё обновлено (или в книге нет сводных), 1 — ошибки (книга с ошибкой
  не сохраняется, следующие книги не обновляются), 2 — открыт Excel пользователя.
#>
param(
    [Parameter(Mandatory = $true)][string]$Books,   # пути через |
    [int]$TimeoutSec = 900
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$paths = @($Books -split '\|' | Where-Object { $_ })

. "$PSScriptRoot\excel_session.ps1"
try {
    $session = Start-ExcelSession
} catch {
    Write-Output ("EXCEL_BUSY: " + $_.Exception.Message)
    exit 2
}
$xl = $session.App
$xl.AskToUpdateLinks = $false
$watchdog = $null
if ($session.Pid -gt 0) {
    $watchdog = Start-Job -ScriptBlock {
        param($p, $s)
        Start-Sleep -Seconds $s
        Stop-Process -Id $p -Force -ErrorAction SilentlyContinue
    } -ArgumentList $session.Pid, $TimeoutSec
}

$failed = $false
$wb = $null
try {
    foreach ($path in $paths) {
        $name = [System.IO.Path]::GetFileName($path)
        $t0 = Get-Date
        $wb = $xl.Workbooks.Open($path)
        $models = @()
        foreach ($c in $wb.Connections) {
            $isModel = $false
            # 7 = сама модель; запрос, загруженный в модель, помечен InModel.
            try { $isModel = ($c.Type -eq 7) -or [bool]$c.InModel } catch { }
            if ($isModel) { $models += $c }
        }
        $caches = 0
        try { $caches = $wb.PivotCaches().Count } catch { }
        if ($models.Count -eq 0 -and $caches -eq 0) {
            $wb.Close($false); $wb = $null
            Write-Output ("SKIP ${name}: no model connection and no pivot cache")
            continue
        }

        $bad = $false
        foreach ($c in $models) {
            try { $c.OLEDBConnection.BackgroundQuery = $false } catch { }
            try {
                $c.Refresh()
                $xl.CalculateUntilAsyncQueriesDone()
            } catch {
                $bad = $true
                Write-Output ("ERROR ${name}: model connection '" + $c.Name + "': " + $_.Exception.Message)
            }
        }
        if (-not $bad) {
            foreach ($pc in $wb.PivotCaches()) {
                try { $pc.Refresh() } catch {
                    $bad = $true
                    Write-Output ("ERROR ${name}: pivot cache: " + $_.Exception.Message)
                }
            }
        }
        if ($bad) {
            $failed = $true
            $wb.Close($false); $wb = $null
            Write-Output "FAILED ${name}: not saved, next books skipped"
            break
        }
        $wb.Save()
        $wb.Close($false); $wb = $null
        Write-Output ("OK ${name} model and pivots refreshed in " + [math]::Round(((Get-Date) - $t0).TotalSeconds, 1) + " s")
    }
}
catch {
    $failed = $true
    Write-Output ("ERROR: " + $_.Exception.Message)
}
finally {
    if ($wb) { try { $wb.Close($false) } catch { } }
    Stop-ExcelSession $session
    if ($watchdog) { Stop-Job $watchdog -ErrorAction SilentlyContinue; Remove-Job $watchdog -Force -ErrorAction SilentlyContinue }
}
if ($failed) { exit 1 } else { exit 0 }
