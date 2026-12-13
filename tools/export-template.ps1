# Exports the empty structure of TACHETER V12.xlsx to addin/src/js/template.js, so the panel can set up a new
# workbook (Administration > Workbook set-up, or the first-run screen in an empty workbook).
# What it holds: every entry table (columns, formulas, number formats, drop-down lists, header style, position),
# the rows of the reference tables (types, statuses, currencies, chart of accounts, standard terms), the
# Model Parameters Dashboard, the Lists sheet and the workbook names.
# Customer, supplier, product, order, overhead, payroll and funding rows are NOT exported: this file is uploaded.
# Read-only: V12 is opened and not saved. (Up to 02/12/2026 the source was TACHE TOOL V11.xlsm.)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
. "$PSScriptRoot\XlSession.ps1"

$sheetOrder = 'Model Parameters Dashboard','Accounts','FX','Entities','Commercial Terms','Product','Orders','Lists','Overheads','Payroll','Funding'
# reference tables whose rows go into the template; the rest start empty.
# optional: the user can leave these out when setting up (their own chart of accounts, terms or types)
$seed = @{
    'TxStatus'='';'Sections'='';'Fx'='';'AppliedFx'='';'Relationships'='';'EntityStatus'='';'TermTypes'='';'AppliesTo'='';'ParamUnits'='';
    'ElementTypes'='';'OrderTypes'='';'RevStatus'='';'TxTypes'='';'FeeBasis'='';'Scenarios'='';'Frequencies'='';'FundingTypes'='';
    'AccountGroups'='accounts';'Accounts'='accounts';'CommercialTerms'='terms';'TermParameters'='terms';'EntityTypes'='types'
}
$extraColumns = @{ 'Orders' = @('Source Ref', 'List Price', 'Fulfil'); 'Products' = @('SKU', 'Currency', 'ParentID', 'OptionNames', 'OptionValues', 'PackQty'); 'Employees' = @('Currency'); 'Funding' = @('Currency'); 'EntityContracts' = @('Start', 'End') }      # input columns the panel adds to existing workbooks
$extraProps = @{ 'Orders|List Price' = 'nf: "#,##0.00"'; 'Products|Currency' = 'list: "=_Currencies#"'; 'Products|PackQty' = 'nf: "0"'; 'Employees|Currency' = 'list: "=_Currencies#"'; 'Funding|Currency' = 'list: "=_Currencies#"'; 'EntityContracts|Start' = 'nf: "dd/mm/yyyy"'; 'EntityContracts|End' = 'nf: "dd/mm/yyyy"' }
# Calculated columns changed since V12 (03/12/2026, currency): new workbooks get these, and Repair rewrites them in older ones (upd).
# Amounts stay in the currency they were entered in; these only work out a product's cost and price in its own currency,
# and an order's list price and cost in the order's currency (at the current FX rates) when it has no List Price of its own.
$fxOf = 'XLOOKUP({0},AppliedFx[Curr],AppliedFx[RatetoGBP],1)'
# Variants (04/12/2026): a product with a ParentID uses its own element rows plus its parent's (times PackQty, blank = 1),
# except the parent's rows for an element the variant lists itself (its own row replaces them). w is each
# ProductElements row's weight for this product: 1 for its own rows, PackQty for the parent's rows it inherits, 0 otherwise.
# Products without a parent keep the plain SUMIFS/MAXIFS/MINIFS/COUNTIFS.
$vw = 'LET(pid,[@ProductID],par,[@ParentID],k,IF(N([@PackQty])=0,1,[@PackQty]),ids,ProductElements[ProductID],w,(ids=pid)+k*(ids=par)*ISNA(XMATCH(ProductElements[ElementID],FILTER(ProductElements[ElementID],ids=pid,"~"))),{0})'
$formulaOverrides = @{
    'Products|BaseCost' = '=IF([@ParentID]="",SUMIFS(ProductElements[LineCost],ProductElements[ProductID],[@ProductID]),' + ($vw -f 'SUM(FILTER(ProductElements[LineCost]*w,w>0,0))') + ')'
    'Products|LeadTime' = '=IF([@ParentID]="",MAXIFS(ProductElements[LeadTime],ProductElements[ProductID],[@ProductID]),' + ($vw -f 'MAX(FILTER(ProductElements[LeadTime],w>0,0))') + ')'
    'Products|PayTerms' = '=IF([@ParentID]="",MINIFS(ProductElements[PayDays],ProductElements[ProductID],[@ProductID]),' + ($vw -f 'MIN(FILTER(ProductElements[PayDays],w>0,0))') + ')'
    'Products|Elements' = '=IF([@ParentID]="",COUNTIFS(ProductElements[ProductID],[@ProductID]),' + ($vw -f 'SUM(--(w>0))') + ')'
    # Import duty (07/12/2026): the worst-case source is chosen on its landed cost (net + the supplier's import duty),
    # and the element's unit cost includes the duty. The supplier is still paid the net cost (the Ledger books duty apart).
    # MAXIFS, not SORTBY over a FILTER: tested in Excel, the SORTBY version wasn't recalculated when a duty term changed
    # the landed costs (only a full recalculation caught up). Ties go to the first source in the table.
    'ProductElements|SourceID' = '=LET(e,[@ElementID],m,MAXIFS(ElementSources[LandedQ1GBP],ElementSources[ElementID],e,ElementSources[Status],"Active"),IF(COUNTIFS(ElementSources[ElementID],e,ElementSources[Status],"Active")=0,"",XLOOKUP(1,(ElementSources[ElementID]=e)*(ElementSources[Status]="Active")*(ElementSources[LandedQ1GBP]=m),ElementSources[SourceID],"")))'
    'ProductElements|UnitCost' = '=IF([@SourceID]="",NA(),LET(g,XLOOKUP([@SourceID],ElementSources[SourceID],ElementSources[LandedQ1GBP]),pc,XLOOKUP([@ProductID],Products[ProductID],Products[Currency],""),g/' + ($fxOf -f 'IF(pc="",ReportingCurrency,pc)') + '))'
    'Orders|Rate' = '=LET(r,XLOOKUP([@[Product ID]],Products[ProductID],Products[BaseCost],NA()),pc,XLOOKUP([@[Product ID]],Products[ProductID],Products[Currency],""),p,IF(pc="",ReportingCurrency,pc),o,IF([@Currency]="",p,[@Currency]),IF(p=o,r,r*' + ($fxOf -f 'p') + '/' + ($fxOf -f 'o') + '))'
    'Orders|SP Full' = '=IF(N([@[List Price]])<>0,[@[List Price]],LET(r,XLOOKUP([@[Product ID]],Products[ProductID],Products[SSP],NA()),pc,XLOOKUP([@[Product ID]],Products[ProductID],Products[Currency],""),p,IF(pc="",ReportingCurrency,pc),o,IF([@Currency]="",p,[@Currency]),IF(p=o,r,r*' + ($fxOf -f 'p') + '/' + ($fxOf -f 'o') + ')))'
}
# Calculated columns added since V12, at the right-hand end of a table (add: true, so Repair adds them to older workbooks).
# The supplier's Import duty term valid today, found as the panel's T.termResolver does: their own contract, then the
# default for their type, then the default for all suppliers (DefaultTerms); the latest start wins. {0} = parameter name.
$dutyOf = 'LET(sup,[@SupplierID],d,TODAY(),k,"Import duty",ty,XLOOKUP(sup,Entities[EntityID],Entities[TypeID],""),rl,XLOOKUP(sup,Entities[EntityID],Entities[Relationship],""),' +
    'ok,LAMBDA(s,e,((s="")+(s<=d)>0)*((e="")+(e>=d)>0)),pk,LAMBDA(ids,st,m,IF(SUM(m)=0,"",INDEX(SORTBY(FILTER(ids,m),FILTER(st,m)+0,-1),1))),' +
    'dk,XLOOKUP(DefaultTerms[TermID],CommercialTerms[TermID],CommercialTerms[TermType],""),' +
    'a,pk(EntityContracts[TermID],EntityContracts[Start],(EntityContracts[EntityID]=sup)*(EntityContracts[TermType]=k)*ok(EntityContracts[Start],EntityContracts[End])),' +
    'b,IF(a<>"",a,IF(ty="","",pk(DefaultTerms[TermID],DefaultTerms[Start],(DefaultTerms[TypeID]=ty)*(dk=k)*ok(DefaultTerms[Start],DefaultTerms[End])))),' +
    't,IF(b<>"",b,pk(DefaultTerms[TermID],DefaultTerms[Start],(DefaultTerms[TypeID]="")*(DefaultTerms[Relationship]=rl)*(dk=k)*ok(DefaultTerms[Start],DefaultTerms[End]))),' +
    'IF(OR(sup="",t=""),0,N(XLOOKUP(1,(TermParameters[TermID]=t)*(TermParameters[ParameterName]="{0}"),TermParameters[ParameterValue],0))))'
$extraCalc = @{
    'ElementSources' = @(
        @{ n = 'DutyPct'; f = '=' + ($dutyOf -f 'Duty'); nf = '0.0%' },
        @{ n = 'DutyUnit'; f = '=' + ($dutyOf -f 'Charge per unit'); nf = '#,##0.0000' },
        @{ n = 'LandedQ1GBP'; f = '=[@CostQ1GBP]*(1+[@DutyPct])+[@DutyUnit]'; nf = '#,##0.0000' }
    )
}
$neutral = @{    # Dashboard values a new business starts from (the dates are set by the panel)
    'D10'=0;'D17'=0;'D18'=0;'D22'=0;'D23'=0;'D26'=0;'D32'=0;'D33'=0;'D36'=0;'D37'=0;'D42'=0;'D40'='GBP';'D41'=0.2
}

function J($v) {
    if ($null -eq $v) { return 'null' }
    if ($v -is [bool]) { return $v.ToString().ToLower() }
    if ($v -is [double] -or $v -is [int]) { return [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0}', $v) }
    $s = [string]$v
    return '"' + ($s.Replace('\', '\\').Replace('"', '\"').Replace("`r", '').Replace("`n", '\n')) + '"'
}
function Hex($bgr) { $b = [int]$bgr; return '#{0:X2}{1:X2}{2:X2}' -f ($b -band 255), (($b -shr 8) -band 255), (($b -shr 16) -band 255) }
function Val($cell) { try { $t = $cell.Validation.Type; if ($t -eq 3) { return "$($cell.Validation.Formula1)" } } catch {}; return $null }

$sb = New-Object System.Text.StringBuilder
Invoke-Xl -Path (Join-Path $root 'TACHETER V12.xlsx') -Script {
    param($xl, $wb)
    [void]$sb.AppendLine('/* Generated by tools/export-template.ps1 from TACHETER V12.xlsx - the empty Antic workbook (no business data). */')
    [void]$sb.AppendLine('window.T = window.T || {};')
    [void]$sb.AppendLine('T.TEMPLATE = {')
    # ---- sheets: title and note in B2/B3, column widths (points) over the used columns
    [void]$sb.AppendLine('  sheets: [')
    foreach ($sn in $sheetOrder) {
        $ws = $wb.Worksheets.Item($sn)
        $used = $ws.UsedRange
        $lastCol = $used.Column + $used.Columns.Count - 1
        # null = leave the default width (hidden spacer columns aren't copied)
        $widths = @(); for ($c = 1; $c -le $lastCol; $c++) { $w = $ws.Columns.Item($c).Width; if ($w -gt 0) { $widths += (J ([math]::Round($w, 1))) } else { $widths += 'null' } }
        $title = $null; $note = $null
        if ($sn -ne 'Model Parameters Dashboard' -and $sn -ne 'Lists') { $title = $ws.Range('B2').Value2; $note = $ws.Range('B3').Value2 }
        [void]$sb.AppendLine("    { name: $(J $sn), title: $(J $title), note: $(J $note), widths: [$($widths -join ',')] },")
    }
    [void]$sb.AppendLine('  ],')
    # ---- tables
    [void]$sb.AppendLine('  tables: [')
    $dropTerms = @()
    foreach ($sn in $sheetOrder) {
        $ws = $wb.Worksheets.Item($sn)
        # a table that gains columns pushes the tables to its right along, so a blank column still separates them
        # (Excel stretches a table over a neighbour that touches it)
        $grow = @()
        foreach ($lo in $ws.ListObjects) { $n = @($extraColumns[$lo.Name] | Where-Object { $_ }).Count + @($extraCalc[$lo.Name] | Where-Object { $_ }).Count; if ($n) { $grow += ,@(($lo.Range.Column + $lo.ListColumns.Count - 1), $n) } }
        foreach ($lo in $ws.ListObjects) {
            $shift = 0; foreach ($g in $grow) { if ($lo.Range.Column -gt $g[0]) { $shift += $g[1] } }
            $cols = @(); $names = @(); $isFormula = @()
            foreach ($c in $lo.ListColumns) {
                $f = ''; $nf = 'General'; $list = $null
                if ($c.DataBodyRange) {
                    $cell = $c.DataBodyRange.Cells.Item(1)
                    $f = "$($cell.Formula)"; if (-not $f.StartsWith('=')) { $f = '' }
                    $nf = "$($cell.NumberFormat)"; $list = Val $cell
                    # money columns hold amounts in different currencies, so no fixed £ sign
                    $pound = [string][char]0x00A3    # not typed here: PowerShell 5.1 reads this file as ANSI
                    $nf = $nf -replace ('^\\?"?' + $pound + '"?'), '' -replace ('\[\$' + $pound + '-[0-9A-F]+\]'), ''
                }
                $upd = $false
                if ($formulaOverrides.ContainsKey("$($lo.Name)|$($c.Name)")) { $f = $formulaOverrides["$($lo.Name)|$($c.Name)"]; $upd = $true }
                if ($list -eq '' -and $c.Name -eq 'SupplierID') { $list = '=_SupplierIDs#' }
                if ($list -eq '') { $list = $null }
                $hdr = $c.Range.Cells.Item(1)
                $parts = @("n: $(J $c.Name)")
                if ($f) { $parts += "f: $(J $f)" }
                if ($upd) { $parts += 'upd: true' }
                if ($nf -ne 'General') { $parts += "nf: $(J $nf)" }
                if ($list) { $parts += "list: $(J $list)" }
                if ($hdr.Font.Bold) { $parts += 'input: true' }
                $cols += '{ ' + ($parts -join ', ') + ' }'
                $names += $c.Name; $isFormula += [bool]$f
            }
            foreach ($x in @($extraColumns[$lo.Name])) { if ($x) { $p = $extraProps["$($lo.Name)|$x"]; $cols += "{ n: $(J $x)$(if ($p) { ', ' + $p }), input: true }" } }
            foreach ($x in @($extraCalc[$lo.Name])) { if ($x) { $cols += "{ n: $(J $x.n), f: $(J $x.f), add: true, nf: $(J $x.nf) }" } }
            $rowsJs = ''
            if ($seed.ContainsKey($lo.Name) -and $lo.DataBodyRange) {
                $v = $lo.DataBodyRange.Value2; $rows = @()
                for ($r = 1; $r -le $v.GetLength(0); $r++) {
                    # sample terms that aren't a sensible start for another business
                    if ($lo.Name -eq 'CommercialTerms' -and "$($v[$r, 4])" -like 'Free flowers*') { $dropTerms += "$($v[$r, 1])"; continue }
                    if ($lo.Name -eq 'TermParameters' -and $dropTerms -contains "$($v[$r, 2])") { continue }
                    $cells = @(); for ($c = 1; $c -le $names.Count; $c++) { if ($isFormula[$c - 1]) { $cells += 'null' } else { $cells += J $v[$r, $c] } }
                    $rows += '[' + ($cells -join ',') + ']'
                }
                $rowsJs = ", rows: [" + ($rows -join ', ') + "]"
                if ($seed[$lo.Name]) { $rowsJs += ", optional: $(J $seed[$lo.Name])" }
            }
            $first = $lo.HeaderRowRange.Cells.Item(1)
            $at = $ws.Cells.Item($first.Row, $first.Column + $shift).Address(0, 0)
            [void]$sb.AppendLine("    { name: $(J $lo.Name), sheet: $(J $sn), at: $(J $at), columns: [" + ($cols -join ', ') + "]$rowsJs },")
        }
    }
    [void]$sb.AppendLine('  ],')
    # ---- loose cells: the Dashboard, the Lists sheet and the two list formulas kept on FX and Accounts
    [void]$sb.AppendLine('  cells: [')
    foreach ($spec in @(@('Model Parameters Dashboard', 'B2:H61'), @('Lists', 'B2:AH5'), @('FX', 'H5'), @('Accounts', 'S2'), @('Accounts', 'U5'))) {
        $ws = $wb.Worksheets.Item($spec[0])
        foreach ($cell in $ws.Range($spec[1]).Cells) {
            $f = "$($cell.Formula)"
            if ($f -eq '') { continue }
            $a = $cell.Address(0, 0)
            if ($spec[0] -eq 'Model Parameters Dashboard' -and $neutral.ContainsKey($a)) { $f = $neutral[$a] }
            elseif ($f -match '^-?[\d.]+(E-?\d+)?$') { $f = [double]$f }
            $parts = @("s: $(J $spec[0])", "a: $(J $a)", "v: $(J $f)")
            if ("$($cell.NumberFormat)" -ne 'General') { $parts += "nf: $(J "$($cell.NumberFormat)")" }
            if ($cell.Font.Bold) { $parts += 'b: true' }
            if ($cell.Font.Size -ne 11) { $parts += "sz: $($cell.Font.Size)" }
            if ($cell.Font.Color -ne 0) { $parts += "fc: $(J (Hex $cell.Font.Color))" }
            if ($cell.Interior.Color -ne 16777215) { $parts += "fill: $(J (Hex $cell.Interior.Color))" }
            $l = Val $cell; if ($l) { $parts += "list: $(J $l)" }
            [void]$sb.AppendLine('    { ' + ($parts -join ', ') + ' },')
        }
    }
    [void]$sb.AppendLine('  ],')
    # ---- workbook names (Dashboard parameters, drop-down lists, TERMVALUE); old Commentary names are left out
    [void]$sb.AppendLine('  names: {')
    foreach ($nm in $wb.Names) {
        $n = $nm.Name; $r = "$($nm.RefersTo)"
        if ($n -like '_xl*' -or $n -like '*!*' -or $r -match '#REF|#NAME|Commentary!') { continue }
        [void]$sb.AppendLine("    $(J $n): $(J $r),")
    }
    [void]$sb.AppendLine('  }')
    [void]$sb.AppendLine('};')
}
$out = Join-Path $root 'addin\src\js\template.js'
[IO.File]::WriteAllText($out, $sb.ToString(), [Text.UTF8Encoding]::new($false))
"written $out"
