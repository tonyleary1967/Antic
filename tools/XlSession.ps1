# Opens a workbook in a hidden Excel with macros disabled, runs a script block, and always closes Excel.
# Usage:  . .\tools\XlSession.ps1 ;  Invoke-Xl -Path $p -Save:$true -Script { param($xl, $wb) ... }

function Invoke-Xl {
    param(
        [Parameter(Mandatory)] [string] $Path,
        [Parameter(Mandatory)] [scriptblock] $Script,
        [switch] $Save
    )
    $xl = New-Object -ComObject Excel.Application
    $wb = $null
    try {
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $xl.AskToUpdateLinks = $false
        $xl.EnableEvents = $false
        $xl.AutomationSecurity = 3          # msoAutomationSecurityForceDisable - no macros run
        # Read-only unless the script saves: a workbook in OneDrive opened for editing can be saved by Excel's
        # AutoSave (for example after the recalculation on opening), even though it's closed without saving.
        $wb = $xl.Workbooks.Open($Path, 0, (-not $Save))   # UpdateLinks:=0, ReadOnly:=not saving
        try { $wb.AutoSaveOn = $false } catch { }
        # A workbook saved in Automatic mode recalculates as it opens and Excel rejects calls meanwhile
        # (RPC_E_CALL_REJECTED), so retry for up to two minutes
        for ($try = 1; ; $try++) {
            try { $xl.Calculation = -4135; $xl.ScreenUpdating = $false; break }   # xlCalculationManual while restructuring
            catch { if ($try -ge 60 -or "$($_.Exception.Message)" -notmatch 'rejected|busy') { throw }; Start-Sleep -Seconds 2 }
        }
        # ...and wait until Excel is idle again
        for ($try = 1; $try -le 120; $try++) { try { if ($xl.Ready -and $xl.CalculationState -eq 0) { break } } catch {}; Start-Sleep -Seconds 1 }
        try { & $Script $xl $wb }
        catch { Write-Host "ERROR: $($_.Exception.Message)"; Write-Host $_.InvocationInfo.PositionMessage; Write-Host $_.ScriptStackTrace; throw }
        if ($Save) {
            # Saved in automatic mode. Sheets that use VBA functions recalculate when the user opens it with macros on.
            try { $xl.Calculation = -4105 } catch { Write-Host "note: automatic calculation raised: $($_.Exception.Message)" }
            $wb.Save()
        }
    }
    finally {
        if ($wb) { $wb.Close($false) | Out-Null }
        $xl.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# Returns a table's rows as PSCustomObjects (header -> value). Uses .Value2 so dates come back as serials.
function Get-XlTable {
    param($wb, [string] $Name)
    $lo = $null
    foreach ($ws in $wb.Worksheets) { foreach ($t in $ws.ListObjects) { if ($t.Name -eq $Name) { $lo = $t } } }
    if (-not $lo) { throw "Table $Name not found" }
    $heads = @(); foreach ($c in $lo.ListColumns) { $heads += $c.Name }
    if (-not $lo.DataBodyRange) { return @() }
    $v = $lo.DataBodyRange.Value2
    $rows = $v.GetLength(0); $cols = $v.GetLength(1)
    $out = New-Object System.Collections.Generic.List[object]
    for ($r = 1; $r -le $rows; $r++) {
        $o = [ordered]@{}
        for ($c = 1; $c -le $cols; $c++) { $o[$heads[$c-1]] = $v[$r, $c] }
        $out.Add([pscustomobject]$o)
    }
    return $out
}

function Find-XlTable {
    param($wb, [string] $Name)
    foreach ($ws in $wb.Worksheets) { foreach ($t in $ws.ListObjects) { if ($t.Name -eq $Name) { return $t } } }
    return $null
}
