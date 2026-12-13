# Sets the LTF order status to report as Forecast (RevStatus[RepType]) in a V11 workbook. Safe to run again.
#   & tools\set-ltf-forecast.ps1 -Path 'C:\...\TACHE TOOL V11.xlsm'      (Excel must not have the file open)
param([Parameter(Mandatory)] [string] $Path)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\XlSession.ps1"
Invoke-Xl -Path $Path -Save -Script {
    param($xl, $wb)
    $lo = Find-XlTable $wb 'RevStatus'
    $sc = $lo.ListColumns.Item('Status').Index; $rc = $lo.ListColumns.Item('RepType').Index
    $first = $lo.DataBodyRange.Row; $col = $lo.DataBodyRange.Column
    $v = $lo.DataBodyRange.Value2
    for ($r = 1; $r -le $v.GetLength(0); $r++) {
        if ("$($v[$r, $sc])" -eq 'LTF') {
            $cell = $lo.Parent.Range($lo.Parent.Cells.Item($first + $r - 1, $col + $rc - 1).Address(0, 0))
            $cell.Value2 = 'Forecast'
            "LTF now reports as Forecast in $Path"
        }
    }
}
