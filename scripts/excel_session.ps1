<#
  Shared helper (dot-source it): starts its own Excel, waits until COM answers, closes only that Excel.
  A leftover automation Excel (not visible, no workbooks) is closed first by Remove-HiddenExcel;
  a visible Excel or one with open books is never touched.

  . "$PSScriptRoot\excel_session.ps1"
  $s = Start-ExcelSession            # refuses to run if a user's Excel is already open (use -AllowRunning to override)
  $xl = $s.App
  ...
  Stop-ExcelSession $s
#>

function Remove-HiddenExcel {
    <#
      Closes a leftover automation Excel: not visible and no workbooks open (an aborted script
      leaves such an instance, and a user cannot close it from the screen). A visible Excel or
      one with open books is never touched: the caller then reports busy as before.
    #>
    # An instance started by another script may survive Quit while that script still holds it,
    # so the process behind the hidden COM application is closed by pid (no books = nothing to lose).
    Add-Type -Namespace Win -Name NativeHidden -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern int GetWindowThreadProcessId(System.IntPtr hWnd, out int pid);
"@ -ErrorAction SilentlyContinue
    for ($attempt = 0; $attempt -lt 3; $attempt++) {
        $procs = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
        if ($procs.Count -eq 0) { return }
        $app = $null
        $attached = $false
        try {
            $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
            $attached = $true
        } catch { }
        if (-not $attached) {
            Start-Sleep -Milliseconds 1000   # a just started Excel is not in the running object table yet
            continue
        }
        $hidden = $false
        $excelPid = 0
        try {
            $hidden = (-not $app.Visible) -and ($app.Workbooks.Count -eq 0)
            if ($hidden) { [void][Win.NativeHidden]::GetWindowThreadProcessId([System.IntPtr]$app.Hwnd, [ref]$excelPid) }
        } catch { $hidden = $false }
        if (-not $hidden) {
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
            return
        }
        if ($excelPid -le 0 -and $procs.Count -eq 1) { $excelPid = $procs[0].Id }
        try { $app.Quit() } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $deadline = (Get-Date).AddSeconds(10)
        while ((Get-Date) -lt $deadline) {
            if ($excelPid -gt 0) {
                if (-not (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) { break }
            } elseif (@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue).Count -eq 0) { break }
            Start-Sleep -Milliseconds 500
        }
        if ($excelPid -gt 0 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
            Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
            Start-Sleep -Milliseconds 700
        }
        Start-Sleep -Milliseconds 700   # the running object table drops the closed instance
    }
}

function Start-ExcelSession {
    param(
        [int]$StartTimeoutSec = 60,
        [switch]$AllowRunning
    )
    if (-not $AllowRunning) { Remove-HiddenExcel }
    $before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
    # An Excel that a previous script has just closed may still be shutting down: give it a few seconds.
    $wait = (Get-Date).AddSeconds(12)
    while ($before.Count -gt 0 -and -not $AllowRunning -and (Get-Date) -lt $wait) {
        Start-Sleep -Milliseconds 700
        $before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
    }
    if ($before.Count -gt 0 -and -not $AllowRunning) {
        throw "Excel is already running (pid " + (($before | ForEach-Object { $_.Id }) -join ",") + "). Close it or pass -AllowRunning; the script will not touch it."
    }
    $beforeIds = @($before | ForEach-Object { $_.Id })

    # Create our own instance directly through COM. The old way (excel.exe /x + GetActiveObject)
    # waited for the window to get focus: a /x instance registers itself in the running object
    # table only when it is activated, so the script hung until the user switched to Excel.
    $deadline = (Get-Date).AddSeconds($StartTimeoutSec)
    $xl = $null
    $lastErr = ""
    while ((Get-Date) -lt $deadline -and $null -eq $xl) {
        try {
            $cand = New-Object -ComObject Excel.Application
            [void]$cand.Hwnd   # a call that fails while Excel is busy
            $xl = $cand
        } catch {
            $lastErr = $_.Exception.Message
            Start-Sleep -Milliseconds 700
        }
    }
    if ($null -eq $xl) { throw "Excel did not start via COM within $StartTimeoutSec s: $lastErr" }
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false
    $ownPid = 0
    $hwndPid = 0
    Add-Type -Namespace Win -Name NativeSess -MemberDefinition @"
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern int GetWindowThreadProcessId(System.IntPtr hWnd, out int pid);
"@ -ErrorAction SilentlyContinue
    [void][Win.NativeSess]::GetWindowThreadProcessId([System.IntPtr]$xl.Hwnd, [ref]$hwndPid)
    if ($hwndPid -gt 0) { $ownPid = $hwndPid }
    else {
        $new = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $beforeIds -notcontains $_.Id })
        if ($new.Count -gt 0) { $ownPid = $new[0].Id }
    }

    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    return [pscustomobject]@{ App = $xl; Pid = $ownPid }
}

function Stop-ExcelSession {
    param($Session)
    if ($null -eq $Session) { return }
    try { $Session.App.Quit() } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Session.App) } catch { }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # Normal quit first, kill only our own process if it is still alive after 10 s.
    $p = $null
    if ($Session.Pid -gt 0) { $p = Get-Process -Id $Session.Pid -ErrorAction SilentlyContinue }
    if ($p) {
        if (-not $p.WaitForExit(10000)) { Stop-Process -Id $Session.Pid -Force -ErrorAction SilentlyContinue }
    }
}
