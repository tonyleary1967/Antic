# Builds TACHETER V12.xlsx from TACHE TOOL V11.xlsm with the unused V10 leftovers removed
# (docs/cleanup-proposal.md, approved 02/12/2026). V11 is opened from a copy and never changed.
# Saved as .xlsx, which drops all VBA. Run in this PowerShell session:  & tools\build-v12.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
. "$PSScriptRoot\XlSession.ps1"

$src = Join-Path $root 'TACHE TOOL V11.xlsm'
$out = Join-Path $root 'TACHETER V12.xlsx'
$tmp = Join-Path $env:TEMP 'tacheter-v12-source.xlsm'
Copy-Item $src $tmp -Force
if (Test-Path $out) { Remove-Item $out }

# Excel rejects calls while it's busy; this message filter makes COM wait and retry instead of failing
if (-not ('ComRetryFilter' -as [type])) {
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
    [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
    [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class ComRetryFilter : IOleMessageFilter {
    [DllImport("Ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter n, out IOleMessageFilter o);
    public static void Register() { IOleMessageFilter old; CoRegisterMessageFilter(new ComRetryFilter(), out old); }
    public static void Revoke() { IOleMessageFilter old; CoRegisterMessageFilter(null, out old); }
    int IOleMessageFilter.HandleInComingCall(int a, IntPtr b, int c, IntPtr d) { return 0; }
    int IOleMessageFilter.RetryRejectedCall(IntPtr a, int tick, int type) { return (type == 2 && tick < 180000) ? 250 : -1; }
    int IOleMessageFilter.MessagePending(IntPtr a, int b, int c) { return 2; }
}
'@
}
[ComRetryFilter]::Register()

# lists on the Lists sheet that no drop-down, formula or screen uses
$unusedLists = '_Customers','_Suppliers','_CustType','_SuppTypes','_CTerms','_CTType','_Products','_Elements','_MatchedElements'
$unusedNames = @('_StartYear', '_RepMonth', 'FX!_CostTypes') + $unusedLists

function Get-Errors($wb) {
    $n = 0
    foreach ($ws in $wb.Worksheets) {
        try { $n += $ws.UsedRange.SpecialCells(-4123, 16).Count } catch {}   # formulas returning errors
    }
    $n
}

Invoke-Xl -Path $tmp -Script {
    param($xl, $wb)
    $removed = @()

    # 1. names: everything pointing at Commentary, the print areas, and the unused ones
    $names = @(); foreach ($n in $wb.Names) { $names += $n }
    foreach ($n in $names) {
        $nm = $n.Name; $r = "$($n.RefersTo)"
        if ($r -match 'Commentary!' -or $nm -like '*!Print_Area' -or $unusedNames -contains $nm) { $n.Delete(); $removed += "name $nm" }
    }

    # 2. the unused lists: their header (row 4) and spilling formula (row 5)
    $lists = $wb.Worksheets.Item('Lists')
    foreach ($cell in $lists.Range('B4:AH4').Cells) {
        $v = "$($cell.Value2)"
        if ($unusedLists -contains $v) { $cell.Resize(2, 1).Clear(); $removed += "list $($cell.Address(0,0)) $v" }
    }
    # FX!G4:G5 held _CostTypes
    $fx = $wb.Worksheets.Item('FX')
    $g = $fx.Range('G5'); if ("$($g.Formula)".StartsWith('=') -and -not $g.ListObject) { $fx.Range('G4:G5').Clear(); $removed += 'FX!G4:G5 (_CostTypes)' }
    # V10 leftovers on FX: two broken lists (=UNIQUE(#REF!)) and a copy of the H5 currency list (_Currencies)
    foreach ($a in 'B5', 'F5', 'J5') { $c = $fx.Range($a); if ("$($c.Formula)" -match '^=UNIQUE\((#REF!|Fx\[Currency\])\)$') { $c.Clear(); $removed += "FX!$a $($c.Formula)" } }

    # 3. Dashboard rows with no effect: Start Year (5), Report Month (8), Budget flag (9)
    $d = $wb.Worksheets.Item('Model Parameters Dashboard')
    foreach ($row in 5, 8, 9) { $removed += "Dashboard row $row ($($d.Range("B$row").Value2))"; $d.Range("B${row}:H$row").Clear() }

    # 4. the Commentary sheet
    $wb.Worksheets.Item('Commentary').Delete(); $removed += 'sheet Commentary'

    $xl.CalculateFull()
    $errs = Get-Errors $wb
    $bad = @(); foreach ($n in $wb.Names) { if ($n.Name -notlike '_xl*' -and "$($n.RefersTo)" -match '#REF') { $bad += $n.Name } }
    $removed | ForEach-Object { "  removed $_" }
    "error cells after: $errs; names with #REF: $($bad -join ', ')"
    "sheets: " + ((@($wb.Worksheets) | ForEach-Object { $_.Name }) -join ', ')

    $wb.Worksheets.Item('Model Parameters Dashboard').Activate()
    $xl.Calculation = -4105
    $wb.SaveAs($out, 51)    # xlOpenXMLWorkbook: no macros
}
Remove-Item $tmp -ErrorAction SilentlyContinue
"written $out ({0:N0} KB)" -f ((Get-Item $out).Length / 1KB)
