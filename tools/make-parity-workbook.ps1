# Builds a copy of a workbook that holds the CURRENT template formulas, recalculated by Excel, for the online
# parity test (tests/derivetest.js). It adds any template column or table the copy lacks, writes every template
# formula into its column, sets the TERMVALUE name, recalculates and saves the COPY. The source is never changed.
# Usage:  & tools\make-parity-workbook.ps1 -Source 'demo\Tacheter Demo.xlsm' -Out "$env:TEMP\antic-parity.xlsm" -TemplateJson <file>
#   TemplateJson: the template dumped by node (tables with columns n/f/input, and names); see tests/README in derivetest.js.
# Keep -Out outside OneDrive, so AutoSave never syncs the working copy.
#   -Extras adds rows to the COPY that the demo lacks, so every formula path is exercised: a product variant (pack of 6,
#   one element of its own), a USD-priced product, import duty (a supplier's own term and a supplier-type default),
#   a product with no active source (#N/A), and orders with % fees, £/unit licences, list prices and overrides.
param([Parameter(Mandatory)] [string] $Source, [Parameter(Mandatory)] [string] $Out, [Parameter(Mandatory)] [string] $TemplateJson, [switch] $Extras)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
. "$PSScriptRoot\XlSession.ps1"
$src = if ([IO.Path]::IsPathRooted($Source)) { $Source } else { Join-Path $root $Source }
Copy-Item -LiteralPath $src -Destination $Out -Force
$tpl = [IO.File]::ReadAllText($TemplateJson, [Text.Encoding]::UTF8) | ConvertFrom-Json

Invoke-Xl -Path $Out -Save -Script {
    param($xl, $wb)
    $tables = @{}
    foreach ($ws in $wb.Worksheets) { foreach ($lo in $ws.ListObjects) { $tables[$lo.Name] = $lo } }

    # DefaultTerms (made by the panel, not in the template): an empty table to the right of Commercial Terms' contents
    if (-not $tables.ContainsKey('DefaultTerms')) {
        $ws = $wb.Worksheets.Item('Commercial Terms')
        $col = $ws.UsedRange.Column + $ws.UsedRange.Columns.Count + 2
        $heads = 'DefaultTermID', 'Relationship', 'TypeID', 'TermID', 'Start', 'End'
        $rng = $ws.Range($ws.Cells.Item(5, $col), $ws.Cells.Item(6, $col + $heads.Count - 1))
        $lo = $ws.ListObjects.Add(1, $rng, $null, 1)
        $lo.Name = 'DefaultTerms'
        for ($i = 0; $i -lt $heads.Count; $i++) { $lo.ListColumns.Item($i + 1).Name = $heads[$i] }
        $tables['DefaultTerms'] = $lo
        Write-Host 'added table DefaultTerms'
    }

    # 1. Every template column the copy lacks (at the right; beside another table, as the second column instead)
    foreach ($t in $tpl.tables) {
        if (-not $tables.ContainsKey($t.name)) { continue }
        $lo = $tables[$t.name]
        $have = @{}; foreach ($c in $lo.ListColumns) { $have[$c.Name] = $true }
        foreach ($c in $t.columns) {
            if ($have.ContainsKey($c.n)) { continue }
            try { $new = $lo.ListColumns.Add(); $new.Name = $c.n }
            catch { [void]$lo.Range.Columns.Item(2).EntireColumn.Insert(); $lo.ListColumns.Item(2).Name = $c.n }
            $have[$c.n] = $true
            Write-Host "added column $($t.name)[$($c.n)]"
        }
    }
    # 1b. Extra rows for formula paths the demo doesn't reach (the copy only)
    if ($Extras) {
        Add-Type -AssemblyName Microsoft.VisualBasic
        # Value2 writes of mixed types need CallByName from PowerShell (see CLAUDE.md, COM quirks)
        function Set-Cell($cell, $v) { [void][Microsoft.VisualBasic.Interaction]::CallByName($cell, 'Value2', [Microsoft.VisualBasic.CallType]::Let, $v) }
        function Add-Row($name, $h) {
            $lo = $tables[$name]; $row = $lo.ListRows.Add()
            foreach ($k in $h.Keys) { Set-Cell $row.Range.Columns.Item($lo.ListColumns.Item($k).Index) $h[$k] }
        }
        function Set-Value($name, $keyCol, $keyVal, $col, $val) {
            $lo = $tables[$name]; $keys = $lo.ListColumns.Item($keyCol).DataBodyRange.Value2
            for ($i = 1; $i -le $keys.GetLength(0); $i++) { if ("$($keys[$i, 1])" -eq $keyVal) { Set-Cell $lo.ListColumns.Item($col).DataBodyRange.Rows.Item($i) $val; return } }
            throw "$name $keyVal not found"
        }
        Add-Row 'TermTypes' @{ TermTypeID = 'TT90'; TermType = 'Import duty' }
        Add-Row 'CommercialTerms' @{ TermID = 'CT901'; TermTypeID = 'TT90'; AppliesTo = 'Supplier'; Name = 'Duty 10% + 2p'; Description = 'parity test' }
        Add-Row 'CommercialTerms' @{ TermID = 'CT902'; TermTypeID = 'TT90'; AppliesTo = 'Supplier'; Name = 'Duty 5%'; Description = 'parity test' }
        Add-Row 'TermParameters' @{ TermParamID = 'TP9001'; TermID = 'CT901'; ParameterName = 'Duty'; ParameterValue = 0.1; Unit = '%' }
        Add-Row 'TermParameters' @{ TermParamID = 'TP9002'; TermID = 'CT901'; ParameterName = 'Charge per unit'; ParameterValue = 0.02; Unit = [char]0xA3 }
        Add-Row 'TermParameters' @{ TermParamID = 'TP9003'; TermID = 'CT902'; ParameterName = 'Duty'; ParameterValue = 0.05; Unit = '%' }
        Add-Row 'EntityContracts' @{ ContractTermID = 'ET9001'; EntityID = 'V001'; TermID = 'CT901' }
        $r = $tables['DefaultTerms'].ListRows.Add(); $lo = $tables['DefaultTerms']
        foreach ($p in @(@('DefaultTermID', 'DT901'), @('Relationship', 'Supplier'), @('TypeID', 'T05'), @('TermID', 'CT902'))) { Set-Cell $r.Range.Columns.Item($lo.ListColumns.Item($p[0]).Index) $p[1] }
        Set-Value 'Products' 'ProductID' 'P002' 'Currency' 'USD'
        Set-Value 'Products' 'ProductID' 'P001' 'OptionNames' 'Pack'
        Add-Row 'Products' @{ ProductID = 'P901'; SKU = 'FLT-0001-6'; Name = 'Dachshund Birthday, pack of 6'; Margin = 0.5; Status = 'Active'; ParentID = 'P001'; OptionValues = '6'; PackQty = 6 }
        Add-Row 'ProductElements' @{ ProductElementID = 'PE901'; ProductID = 'P901'; ElementID = 'E002'; QtyPerProduct = 2 }
        Add-Row 'Elements' @{ ElementID = 'E901'; Type = 'Card'; Name = 'No source yet'; Status = 'Active' }
        Add-Row 'Products' @{ ProductID = 'P902'; SKU = 'FLT-0902'; Name = 'Uncosted card'; Margin = 0.5; Status = 'Active' }
        Add-Row 'ProductElements' @{ ProductElementID = 'PE902'; ProductID = 'P902'; ElementID = 'E901'; QtyPerProduct = 1 }
        $base = @{ 'Order Date' = 46100; Type = 'Sale'; Status = 'Budget'; Version = 'Budget 26-27'; 'Order Freq' = 'Lump-Sum'; Repeats = 1; 'Customer ID' = 'C001'; Quantity = 100; 'Entry Status' = 'Active' }
        $cases = @(
            @{ ID = 'O9001'; 'Product ID' = 'P901'; Currency = 'GBP' },
            @{ ID = 'O9002'; 'Product ID' = 'P002'; Currency = 'Euro'; 'Unit Fee' = 0.05; 'Unit Fee Basis' = '%'; 'Licence Fee' = 0.1; 'Licence Basis' = ([char]0xA3 + '/unit') },
            @{ ID = 'O9003'; 'Product ID' = 'P002'; Currency = 'USD'; 'List Price' = 2.5; 'Returns Enabled' = $true; 'Returns Pct' = 0.1; 'Returns Days' = 30 },
            @{ ID = 'O9004'; 'Product ID' = 'P003'; 'SP Override' = $true; 'OR Sell Price' = 1.99; 'Del Override' = $true; 'OR Del Date' = 46150; 'Shipment Offset' = 3 },
            @{ ID = 'O9005'; 'Product ID' = 'P902'; Type = 'Return' },
            @{ ID = 'O9006'; 'Product ID' = 'P004'; Currency = 'USD'; Discount = 0.15; Type = 'Return'; 'Returns Enabled' = $true; 'Returns Pct' = 0.2 }
        )
        foreach ($c in $cases) { $h = @{} + $base; foreach ($k in $c.Keys) { $h[$k] = $c[$k] }; Add-Row 'Orders' $h }
        Write-Host 'added the extra test rows'
    }
    # 2. The TERMVALUE name, as the template defines it
    foreach ($p in $tpl.names.PSObject.Properties) {
        if ("$($p.Value)" -notmatch '^=LAMBDA') { continue }
        try { $wb.Names.Item($p.Name).RefersTo = $p.Value } catch { [void]$wb.Names.Add($p.Name, $p.Value) }
    }
    # 3. Every template formula into its column (dynamic-array formulas, so Formula2)
    $set = 0
    foreach ($t in $tpl.tables) {
        if (-not $tables.ContainsKey($t.name)) { continue }
        $lo = $tables[$t.name]
        if (-not $lo.DataBodyRange) { continue }
        foreach ($c in $t.columns) {
            if (-not $c.f) { continue }
            try { $lo.ListColumns.Item($c.n).DataBodyRange.Formula2 = $c.f; $set++ }
            catch { Write-Host "could not set $($t.name)[$($c.n)]: $($_.Exception.Message)" }
        }
    }
    Write-Host "set $set formula columns"
    # 4. Recalculate sheet by sheet (no CalculateFull: some old sheets use VBA functions, and macros are off)
    foreach ($i in 1..3) { foreach ($ws in $wb.Worksheets) { $ws.Calculate() } }
}
Write-Host "Wrote $Out"
