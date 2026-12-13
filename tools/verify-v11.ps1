# Read-only checks on TACHE TOOL V11.xlsm (opens it with macros off and doesn't save).
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
. "$PSScriptRoot\XlSession.ps1"

Invoke-Xl -Path (Join-Path $root 'TACHE TOOL V11.xlsm') -Script {
    param($xl, $wb)
    foreach ($ws in @($wb.Worksheets)) {
        if (@('Model Parameters Dashboard','Entities','Commercial Terms','Product','Orders','Lists') -contains $ws.Name) { $ws.Calculate() }
    }

    "== Orders"
    Get-XlTable $wb 'Orders' | Format-Table ID, Customer, 'Product Ordered', Type, Quantity, 'SP Disc', 'Order Value', 'Returns Value', 'Order Cost', 'Unit Fees', 'Licence Amount', 'Gross Profit' -AutoSize | Out-String -Width 250
    $o = Find-XlTable $wb 'Orders'
    foreach ($cn in 'Delivery date','Shipment Date','Latest Returns Date','Customer Settlement Date','Purchase Settlement Date') {
        "  {0,-26}: {1}" -f $cn, ((@($o.ListColumns.Item($cn).DataBodyRange.Cells) | ForEach-Object { $_.Text }) -join ' | ')
    }

    "== Products"
    Get-XlTable $wb 'Products' | Format-Table ProductID, Name, Margin, BaseCost, SSP, LeadTime, PayTerms, Elements -AutoSize | Out-String -Width 200

    "== Terms"
    Get-XlTable $wb 'CommercialTerms' | Format-Table TermID, TermType, AppliesTo, Name, Parameters -AutoSize | Out-String -Width 200

    "== Entities sample"
    Get-XlTable $wb 'Entities' | Where-Object { $_.EntityID -in 'C003','C004','C005','C006','C891','V001','V018' } | Format-Table -AutoSize | Out-String -Width 200

    "== Lists (first value of each)"
    $l = $wb.Worksheets.Item('Lists')
    foreach ($c in 2..27) { $h = $l.Cells.Item(4, $c).Text; if ($h) { "  {0,-17} {1}" -f $h, $l.Cells.Item(5, $c).Text } }

    "== Parameter-name cells on the analysis sheets (calculated one by one; no macros needed)"
    foreach ($t in @(@('Sales_LTF','I15'), @('Sales_LTF','N9'), @('COGS_LTF','H7'), @('COGS_LTF','M9'), @('COGS_LTF','M10'), @('Sales_LTF','C15'), @('Sales_LTF','H15'), @('COGS_LTF','G15'))) {
        $r = $wb.Worksheets.Item($t[0]).Range($t[1]); try { $r.Calculate() } catch {}
        "  {0}!{1} = {2}" -f $t[0], $t[1], $r.Text
    }
}
