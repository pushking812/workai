<#
.SYNOPSIS
  Строит в объединённой книге `ВОР+СО` модель данных и лист `Сводная` (ТЗ §7).

.DESCRIPTION
  Лист `Данные` объединённой книги — таблица `ДанныеОбъединённые` (34 колонки
  связи плюс `Источник`), её пишет Python (`core/report_merge.py`). Модель данных
  и DAX-меры без Excel не собрать (`docs/rework.md` п. 3.1), поэтому скрипт
  открывает книгу в своём скрытом Excel, добавляет запрос `Связь_ВОР_СО` (читает
  таблицу листа), загружает его в модель, задаёт меры как в
  `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` и строит сводную с той же структурой: фильтр
  `ШифрПроекта`, строки `НаименованиеРабот` и `СО_НаименованиеИТехХар`, меры в
  значения. Повторный запуск на той же книге заменяет запрос/меры/сводную.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File scripts\merged_pivot.ps1 -Books "C:\q\ВОР+СО_1.xlsx"

  Коды выхода: 0 — сводная построена (или в книге нет объединённой таблицы),
  1 — ошибки (книга с ошибкой не сохраняется, следующие не обрабатываются),
  2 — открыт Excel пользователя.
#>
param(
    [Parameter(Mandatory = $true)][string]$Books,   # пути через |
    [int]$TimeoutSec = 900
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$paths = @($Books -split '\|' | Where-Object { $_ })

# Лист `Данные` объединённой книги читает запрос; модель и меры — как в шаблоне ВОР+СО.
$dataTable = "ДанныеОбъединённые"
$queryName = "Связь_ВОР_СО"
$pivotSheet = "Сводная"
$pivotName = "СводнаяТаблица"

$m = @"
let
    Source = Excel.CurrentWorkbook(){[Name="$dataTable"]}[Content],
    Итог = Table.TransformColumnTypes(Source, {{"ДатаИзм", type date}, {"КолВо", type number}, {"СО_КолВо", type number},
        {"СтатусПары", type text}, {"ОценкаПары", type number}, {"ЭтоПара", Int64.Type},
        {"ВОР_СтрокГруппы", Int64.Type}, {"СО_СтрокГруппы", Int64.Type}, {"СО_УчтеноОдинРаз", type number},
        {"ВОР_УчтеноОдинРаз", Int64.Type}, {"СО_Справочно", type number}, {"Сравнимо", Int64.Type}})
in
    Итог
"@

# Меры сняты с модели `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` (как в `apply_model_measures.ps1`).
$measures = [ordered]@{}
$measures["СуммаСО"] = @'
VAR s = SUMX('Связь_ВОР_СО'; 'Связь_ВОР_СО'[СО_КолВо] * 'Связь_ВОР_СО'[СО_УчтеноОдинРаз])
RETURN IF(SUM('Связь_ВОР_СО'[Сравнимо]) = 0; BLANK(); IF(s = TRUNC(s); FORMAT(s; "# ##0"); FORMAT(s; "# ##0.###############")))
'@
$measures["ПунктыСО"] = "CONCATENATEX('Связь_ВОР_СО'; 'Связь_ВОР_СО'[СО_NПП]; "" | "")"
$measures["СуммаВОР"] = @'
VAR s = SUMX('Связь_ВОР_СО'; 'Связь_ВОР_СО'[КолВо] * 'Связь_ВОР_СО'[ВОР_УчтеноОдинРаз])
RETURN IF(s = TRUNC(s); FORMAT(s; "# ##0"); FORMAT(s; "# ##0.###############"))
'@
$measures["СтатусСвязи"] = "CONCATENATEX(VALUES('Связь_ВОР_СО'[СтатусПары]); 'Связь_ВОР_СО'[СтатусПары]; "" | "")"
$measures["СправочноСО"] = @'
VAR s = SUMX(SUMMARIZE('Связь_ВОР_СО'; 'Связь_ВОР_СО'[СО_ИмяФайла]; 'Связь_ВОР_СО'[СО_Строка]; "v"; MAX('Связь_ВОР_СО'[СО_Справочно])); [v])
RETURN IF(ISBLANK(MAX('Связь_ВОР_СО'[СО_Справочно])); BLANK(); IF(s = TRUNC(s); FORMAT(s; "# ##0"); FORMAT(s; "# ##0.###############")))
'@
$descriptions = @{
    "СправочноСО" = "Полный объём СО для строк со статусом 'операция над тем же материалом' (один раз на строку СО, в сумму СО не входит)"
    "СтатусСвязи" = "Статус связи ВОР-СО (все статусы строк в ячейке)"
}
# Порядок значений в сводной — как в шаблоне: СуммаВОР, СуммаСО, ПунктыСО, СтатусСвязи, СправочноСО.
$dataFields = @("СуммаВОР", "СуммаСО", "ПунктыСО", "СтатусСвязи", "СправочноСО")
$rowFields = @("НаименованиеРабот", "СО_НаименованиеИТехХар")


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
        $table = $null
        foreach ($ws in $wb.Worksheets) { foreach ($l in $ws.ListObjects) { if ($l.Name -eq $dataTable) { $table = $l } } }
        if (-not $table) {
            $wb.Close($false); $wb = $null
            Write-Output ("SKIP ${name}: no merged data table")
            continue
        }

        # повторный запуск: снять прежние запрос, соединение и сводную
        foreach ($q in @($wb.Queries)) { if ($q.Name -eq $queryName) { [void]$q.Delete() } }
        foreach ($c in @($wb.Connections)) { if ($c.Name -eq "Query - $queryName") { [void]$c.Delete() } }
        $sh = $null
        foreach ($ws in $wb.Worksheets) {
            if ($ws.Name -eq $pivotSheet) {
                foreach ($pt in @($ws.PivotTables())) { [void]$pt.TableRange2.Clear() }
                [void]$ws.Cells.Clear()
                $sh = $ws
            }
        }
        if (-not $sh) {
            $sh = $wb.Worksheets.Add()
            $sh.Name = $pivotSheet
        }

        try { $wb.Queries.FastCombine = $true } catch { }
        [void]$wb.Queries.Add($queryName, $m)
        $connStr = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$queryName;Extended Properties=`"`""
        $conn = $wb.Connections.Add2("Query - $queryName", "Соединение с запросом '$queryName' в книге.",
                                      $connStr, "`"$queryName`"", 6, $true, $false)
        $conn.OLEDBConnection.BackgroundQuery = $false
        $conn.OLEDBConnection.Refresh()
        $xl.CalculateUntilAsyncQueriesDone()

        $model = $wb.Model
        $tbl = $null
        foreach ($mt in $model.ModelTables) { if ($mt.Name -eq $queryName) { $tbl = $mt } }
        if (-not $tbl) { throw "модель не увидела таблицу '$queryName'" }
        $have = @{}
        foreach ($ms in $model.ModelMeasures) { $have[$ms.Name] = $ms }
        foreach ($measureName in $measures.Keys) {
            $description = ""
            if ($descriptions.ContainsKey($measureName)) { $description = $descriptions[$measureName] }
            if ($have.ContainsKey($measureName)) {
                $have[$measureName].Formula = $measures[$measureName]
            } else {
                [void]$model.ModelMeasures.Add($measureName, $tbl, $measures[$measureName],
                                               $model.ModelFormatGeneral, $description)
            }
        }

        $pc = $wb.PivotCaches().Create(2, $wb.Connections.Item("ThisWorkbookDataModel"), 5)
        $pt = $pc.CreatePivotTable($sh.Range("A3"), $pivotName)
        $pt.ManualUpdate = $true
        $pt.RowAxisLayout(0)                              # компактный вид, как в сводной шаблона
        $pt.NullString = ""
        $pt.HasAutoFormat = $false
        $cf = $pt.CubeFields.Item("[$queryName].[ШифрПроекта]")
        $cf.Orientation = 3; $cf.Position = 1             # фильтр отчёта
        $i = 1
        foreach ($n in $rowFields) {
            $f = $pt.CubeFields.Item("[$queryName].[$n]")
            $f.Orientation = 1; $f.Position = $i; $i++
        }
        $j = 1
        foreach ($n in $dataFields) {
            $f = $pt.CubeFields.Item("[Measures].[$n]")
            $f.Orientation = 4; $f.Position = $j; $j++
        }
        $pt.RowGrand = $false
        $pt.ColumnGrand = $false
        $pt.ManualUpdate = $false
        try { $pt.TableStyle2 = "PivotStyleLight16" } catch { }
        $pc.RefreshOnFileOpen = $false
        $wb.Save()
        $wb.Close($false); $wb = $null
        Write-Output ("OK ${name} merged pivot built in " + [math]::Round(((Get-Date) - $t0).TotalSeconds, 1) + " s")
    }
}
catch {
    $failed = $true
    Write-Output ("ERROR: " + $_.Exception.Message + " [" + [System.IO.Path]::GetFileName($path) + "]")
}
finally {
    if ($wb) { try { $wb.Close($false) } catch { } }
    Stop-ExcelSession $session
    if ($watchdog) { Stop-Job $watchdog -ErrorAction SilentlyContinue; Remove-Job $watchdog -Force -ErrorAction SilentlyContinue }
}
if ($failed) { exit 1 } else { exit 0 }
