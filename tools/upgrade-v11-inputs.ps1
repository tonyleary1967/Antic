# Upgrades a V11 workbook in place: accounts, overheads, payroll and funding (docs/reporting-proposal.md, step 1).
# Run in this session (a child powershell can't write to OneDrive):
#   & tools\upgrade-v11-inputs.ps1 -Path 'C:\...\TACHE TOOL V11.xlsm'
# Runs once per workbook: it stops if the Overheads table already exists. build-v11.ps1 calls it at the end.
#
# What it does
#  - Removes the old schedule sheets (Sales_*, COGS_LTF, OOC_*, Data Prep). V10 keeps them.
#  - CoA sheet -> Accounts: AccountGroups (with a P&L Section) and Accounts, stored IDs, linked by ID.
#  - OOC sheet -> Overheads: one Overheads table (positive amounts, Scenario, account by ID) from OOCRaw.
#  - PAYROLL sheet -> Payroll: one Employees table with the monthly cost calculated.
#  - New Capital sheet -> Funding: an empty Funding table (the one sample row is dropped).
#  - Plan_End and OPENING_BANK point at the Model Parameters Dashboard.
param([Parameter(Mandatory)] [string] $Path)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName Microsoft.VisualBasic
. "$PSScriptRoot\XlSession.ps1"
$root = Split-Path $PSScriptRoot -Parent
$logPath = Join-Path $root 'docs\v11-upgrade-inputs-log.txt'
$log = New-Object System.Collections.Generic.List[string]
function Log($m) { $log.Add($m); Write-Host $m }
Log "Upgrade inputs: $Path  ($(Get-Date -Format 'dd/MM/yyyy HH:mm'))"

function Is-Blank($v) { return ($null -eq $v) -or ("$v".Trim() -eq '') }
function Txt($v) { if ($null -eq $v) { return '' } return "$v".Trim() }
function Num($v) { if (Is-Blank $v) { return 0 } return [double]$v }
function Col-Letter([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }; return $s }

function New-Table($ws, [int]$row, [int]$col, [string]$name, [string[]]$headers, $rows, $style) {
    $n = [Math]::Max(1, $rows.Count)
    $arr = New-Object 'object[,]' ($n + 1), $headers.Count
    for ($c = 0; $c -lt $headers.Count; $c++) { $arr[0, $c] = $headers[$c] }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $v = $rows[$r][$c]
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }
            $arr[($r + 1), $c] = $v
        }
    }
    $addr = (Col-Letter $col) + $row + ':' + (Col-Letter ($col + $headers.Count - 1)) + ($row + $n)
    $rng = $ws.Range($addr)
    [Microsoft.VisualBasic.Interaction]::CallByName($rng, 'Value2', [Microsoft.VisualBasic.CallType]::Let, $arr) | Out-Null
    $lo = $ws.ListObjects.Add(1, $rng, [Type]::Missing, 1)
    $lo.Name = $name
    if ($style) { $lo.TableStyle = $style }
    return $lo
}
function Next-Col($lo) { return $lo.Range.Column + $lo.Range.Columns.Count + 1 }
function Add-FormulaColumn($lo, [string]$name, [string]$formula, [string]$format) {
    $lc = $lo.ListColumns.Item($name)
    $lc.DataBodyRange.Formula2 = $formula
    if ($format) { $lc.DataBodyRange.NumberFormat = $format }
}
function Set-Format($lo, [string]$col, [string]$format) { $lo.ListColumns.Item($col).DataBodyRange.NumberFormat = $format }
function Set-ListValidation($lo, [string]$col, [string]$source) {
    $r = $lo.ListColumns.Item($col).DataBodyRange
    $r.Validation.Delete()
    try { $r.Validation.Add(3, 1, 1, $source) | Out-Null; $r.Validation.IgnoreBlank = $true }
    catch { Log "  WARNING: validation '$source' on $($lo.Name)[$col]: $($_.Exception.Message)" }
}
function Mark-Inputs($lo, [string[]]$cols) {
    foreach ($c in $cols) { $h = $lo.HeaderRowRange.Cells.Item(1, $lo.ListColumns.Item($c).Index); $h.Font.Bold = $true; $h.Font.Color = 0xA05000 }
}
function Set-Title($ws, $title) {
    $ws.Range('B2').Value2 = $title; $ws.Range('B2').Font.Size = 16; $ws.Range('B2').Font.Bold = $true
    $ws.Range('B3').Value2 = 'Bold blue headers are inputs; the other columns are calculated. IDs are stored values - never renumber them.'
    $ws.Range('B3').Font.Italic = $true
}

Invoke-Xl -Path $Path -Save -Script {
    param($xl, $wb)
    if (Find-XlTable $wb 'Overheads') { throw 'This workbook already has the Overheads table: it has been upgraded.' }
    $style = (Find-XlTable $wb 'Entities').TableStyle.Name

    # ------------------------------------------------------------ 1. read what's there
    $coa   = @(Get-XlTable $wb 'CoA')
    $grp   = @(Get-XlTable $wb 'AcctGroup')
    $oraw  = @(Get-XlTable $wb 'OOCRaw')
    $ocalc = @(Get-XlTable $wb 'OOC')
    $emp   = @(Get-XlTable $wb 'Employees')
    $pay   = @(Get-XlTable $wb 'Payroll')
    $ents  = @(Get-XlTable $wb 'Entities')
    Log "Read: $($coa.Count) accounts, $($grp.Count) groups, $($oraw.Count) overhead rows, $($emp.Count) employees"

    # ------------------------------------------------------------ 2. remove the old schedule sheets
    $xl.DisplayAlerts = $false
    foreach ($sn in 'Sales_LTF','Sales_Budget','Sales_Actual','COGS_LTF','OOC_LTF','OOC_Budget','OOC_Actual','OOC_Forecast','Data Prep') {
        try { $wb.Worksheets.Item($sn).Delete(); Log "Removed sheet $sn" } catch { Log "  (no sheet $sn)" }
    }

    # ------------------------------------------------------------ 3. accounts
    $section = @{
        'COGS'='Cost of sales'; 'COGS-DEL'='Cost of sales'; 'COGS-LAB'='Cost of sales'; 'COGS-MAT'='Cost of sales'
        'Payroll'='Payroll'; 'STAFF_CON'='Payroll'; 'STAFF_DIR'='Payroll'; 'BURDEN'='Payroll'
        'FIN'='Finance'; 'INT_EXP'='Finance'; 'INT_RXD'='Finance'; 'BNK_CHG'='Finance'; 'FX Losses'='Finance'; 'FX Gains'='Finance'
        'Asset Gain'='Other income'
    }
    $groups = New-Object System.Collections.Generic.List[object]
    $gidByName = @{}
    foreach ($g in $grp) {
        $name = Txt $g.'Acct Group'; if (Is-Blank $name) { continue }
        $gid = 'G' + (Txt $g.ID)
        $sec = if ($section.ContainsKey($name)) { $section[$name] } else { 'Overheads' }
        $groups.Add(@($gid, $name, $sec)); $gidByName[$name] = $gid
    }
    $fill = @{ 'Bad debt'='BadDebt WO'; 'Bank charges'='BNK_CHG'; 'Paypal Fees'='BNK_CHG'; 'Novuna GBP facility fee'='BNK_CHG'; 'Novuna USD facility fee'='BNK_CHG'
               'Interest Paid'='INT_EXP'; 'Meals and entertainment'='GENERAL_ADMIN'; 'Office Supplies'='GENERAL_ADMIN'; 'Consultancy Fees'='PROF_FEES' }
    $accounts = New-Object System.Collections.Generic.List[object]
    $aidByName = @{}
    foreach ($a in $coa) {
        $name = Txt $a.'Cost Item'; if (Is-Blank $name) { continue }
        $gname = Txt $a.'P&L Group'
        if ((Is-Blank $gname) -or $gname -eq '0') {
            if ($fill.ContainsKey($name)) { $gname = $fill[$name]; Log "  account '$name' given group $gname" } else { Log "  account '$name' has no group" }
        }
        $aid = 'A' + (Txt $a.ID)
        $accounts.Add(@($aid, $name, $gidByName[$gname], $null, $null)); $aidByName[$name] = $aid
    }

    $wsA = $wb.Worksheets.Item('CoA')
    foreach ($tn in 'CoA','AcctGroup','CostTypes','TxCategory') { $t = Find-XlTable $wb $tn; if ($t) { $t.Delete() } }
    $wsA.Range('A:R').Clear() | Out-Null; $wsA.Range('V:Z').Clear() | Out-Null
    $wsA.Name = 'Accounts'
    Set-Title $wsA 'Accounts - chart of accounts and P&L groups'
    $tGroups = New-Table $wsA 5 2 'AccountGroups' @('GroupID','Name','Section') $groups $style
    $tAccounts = New-Table $wsA 5 (Next-Col $tGroups) 'Accounts' @('AccountID','Name','GroupID','Group','Section') $accounts $style
    $loSec = New-Table $wsA 5 (Next-Col $tAccounts) 'Sections' @('Section') @(@('Cost of sales'), @('Payroll'), @('Overheads'), @('Finance'), @('Other income')) $style
    Add-FormulaColumn $tAccounts 'Group' '=XLOOKUP([@GroupID],AccountGroups[GroupID],AccountGroups[Name],"")'
    Add-FormulaColumn $tAccounts 'Section' '=XLOOKUP([@GroupID],AccountGroups[GroupID],AccountGroups[Section],"")'
    Log "Accounts: $($groups.Count) groups, $($accounts.Count) accounts"

    # ------------------------------------------------------------ 4. overheads
    $suppId = @{}; foreach ($e in $ents) { if ((Txt $e.Relationship) -eq 'Supplier') { $suppId[(Txt $e.Name)] = Txt $e.EntityID } }
    $freqMap = @{ 'Lump-Sum'='Lump sum'; 'Monthly'='Monthly'; 'Quarterly'='Quarterly'; 'Annual'='Annual' }
    $ohs = New-Object System.Collections.Generic.List[object]
    $n = 0; $positives = 0
    for ($i = 0; $i -lt $oraw.Count; $i++) {
        $r = $oraw[$i]; $c = if ($i -lt $ocalc.Count) { $ocalc[$i] } else { $null }
        $scen = Txt $r.Category
        if ($scen -notin 'Budget','Forecast','Actual') { Log "  drop overhead row $($i+1) '$(Txt $r.Description)': no scenario ('$scen')"; continue }
        $aid = $aidByName[(Txt $r.NC)]
        if (-not $aid) { Log "  drop overhead row $($i+1): account '$(Txt $r.NC)' not found"; continue }
        $freq = $freqMap[(Txt $r.'Cost Type')]
        if (-not $freq) { Log "  drop overhead row $($i+1): cost type '$(Txt $r.'Cost Type')' not supported"; continue }
        if (Is-Blank $r.'Start Date') { Log "  drop overhead row $($i+1): no start date"; continue }
        $total = (Num $r.NetCost) * $(if (Is-Blank $r.Qty) { 1 } else { Num $r.Qty })
        # Actuals were stored as negative costs, so a positive one is a refund or credit: it becomes a negative cost.
        # Budget and forecast rows were typed as positive costs.
        if ($scen -eq 'Actual') {
            if ($total -gt 0) { $positives++; Log "  overhead row $($i+1) '$(Txt $r.Description)' $($total): credit, stored as a negative cost" }
            $amount = -$total
        } else { $amount = [Math]::Abs($total) }
        $vendor = Txt $r.Vendor; $sid = ''; $desc = Txt $r.Description
        if ($vendor -and $vendor -ne 'Various') {
            if ($suppId.ContainsKey($vendor)) { $sid = $suppId[$vendor] } else { $desc = if ($desc) { "$desc ($vendor)" } else { $vendor }; Log "  overhead row $($i+1): vendor '$vendor' isn't a supplier - kept in the description" }
        }
        if (Is-Blank $desc) { $desc = Txt $r.NC }
        $vat = Num $r.'Vat Rate'
        if ((Num $r.'Vat Amount') -ne 0 -and $total -ne 0) { $vat = [Math]::Round([Math]::Abs((Num $r.'Vat Amount') / $total), 4) }
        $end = if ($freq -eq 'Lump sum' -or (Is-Blank $r.'End Date')) { $null } else { [double]$r.'End Date' }
        $cur = if (Is-Blank $r.Currency) { 'GBP' } else { Txt $r.Currency }
        $days = if ($c -and -not (Is-Blank $c.Terms)) { [double]$c.Terms } else { $null }
        $n++
        $ohs.Add(@(('OH{0:0000}' -f $n), $scen, $null, $aid, $sid, $desc, $freq, [double]$r.'Start Date', $end, $amount, $vat, $cur, $days, $null, $null, $null, $null))
    }
    if ($positives) { Log "  note: $positives Actual rows were positive in the old table (refunds or credits) - kept as negative costs" }
    $wsO = $wb.Worksheets.Item('OOC')
    foreach ($tn in 'OOC','OOCRaw','OOCRaw24') { $t = Find-XlTable $wb $tn; if ($t) { $t.Delete() } }
    $wsO.Cells.Clear() | Out-Null
    $wsO.Name = 'Overheads'
    Set-Title $wsO 'Overheads - operating costs by account'
    $ohCols = @('OverheadID','Scenario','Version','AccountID','SupplierID','Description','Frequency','StartDate','EndDate','Amount','VatRate','Currency','PayDays','Account','Group','Section','Supplier')
    $loOH = New-Table $wsO 5 2 'Overheads' $ohCols $ohs $style
    $loSc = New-Table $wsO 5 (Next-Col $loOH) 'Scenarios' @('Scenario') @(@('Budget'), @('Forecast'), @('Actual')) $style
    $loFr = New-Table $wsO 5 (Next-Col $loSc) 'Frequencies' @('Frequency','Meaning') @(@('Lump sum','Once, on the start date'), @('Monthly','Every month from start to end'), @('Quarterly','Every 3 months from start to end'), @('Annual','Every 12 months from start to end')) $style
    Add-FormulaColumn $loOH 'Account' '=XLOOKUP([@AccountID],Accounts[AccountID],Accounts[Name],"")'
    Add-FormulaColumn $loOH 'Group' '=XLOOKUP([@AccountID],Accounts[AccountID],Accounts[Group],"")'
    Add-FormulaColumn $loOH 'Section' '=XLOOKUP([@AccountID],Accounts[AccountID],Accounts[Section],"")'
    Add-FormulaColumn $loOH 'Supplier' '=IF([@SupplierID]="","",XLOOKUP([@SupplierID],Entities[EntityID],Entities[Name],""))'
    foreach ($cn in 'StartDate','EndDate') { Set-Format $loOH $cn 'dd/mm/yyyy' }
    Set-Format $loOH 'Amount' '£#,##0.00'; Set-Format $loOH 'VatRate' '0.0%'; Set-Format $loOH 'PayDays' '0'
    Log "Overheads: $($ohs.Count) rows kept of $($oraw.Count)"

    # ------------------------------------------------------------ 5. payroll
    $emps = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $emp.Count; $i++) {
        $e = $emp[$i]; $p = if ($i -lt $pay.Count) { $pay[$i] } else { $null }
        $name = Txt $e.Name; if (Is-Blank $name) { continue }
        $role = Txt $e.Role; if ($role -eq '0') { $role = '' }
        $end = if ($p -and -not (Is-Blank $p.End)) { [double]$p.End } else { $null }
        $sal = if (Is-Blank $e.Base) { $null } else { [double]$e.Base }
        if ($null -eq $sal) { Log "  employee '$name' has no salary yet" }
        $pen = if ($p -and -not (Is-Blank $p.Pension)) { [double]$p.Pension } else { $null }
        $bonus = if ($p) { Num $p.Bonus } else { 0 }
        $hc = if ($p -and -not (Is-Blank $p.Healthcare)) { [double]$p.Healthcare } else { $null }
        $ob = if ($p -and -not (Is-Blank $p.'Other Benefit')) { [double]$p.'Other Benefit' } else { $null }
        $start = if (Is-Blank $e.Start) { $null } else { [double]$e.Start }
        $emps.Add(@(('EM{0:000}' -f ($emps.Count + 1)), $name, $role, 'All', $start, $end, $sal, $bonus, $pen, $hc, $ob, $null, $null, $null, $null, $null, $null))
    }
    $wsP = $wb.Worksheets.Item('PAYROLL')
    foreach ($tn in 'Payroll','Employees') { $t = Find-XlTable $wb $tn; if ($t) { $t.Delete() } }
    $wsP.Cells.Clear() | Out-Null
    $wsP.Name = 'Payroll'
    Set-Title $wsP 'Payroll - employees and monthly cost'
    $empCols = @('EmployeeID','Name','Role','Scenario','StartDate','EndDate','Salary','Bonus','PensionPct','Healthcare','OtherBenefit',
                 'AdjSalary','MonthlySalary','EmployerNI','Pension','Benefits','MonthlyCost')
    $loE = New-Table $wsP 5 2 'Employees' $empCols $emps $style
    Add-FormulaColumn $loE 'AdjSalary' '=N([@Salary])*(1+Pay_Adjust)' '£#,##0.00'
    Add-FormulaColumn $loE 'MonthlySalary' '=[@AdjSalary]/12' '£#,##0.00'
    Add-FormulaColumn $loE 'EmployerNI' '=MAX(0,[@AdjSalary]/52-_NIEmployer)*_NIEmployerRate*52/12' '£#,##0.00'
    Add-FormulaColumn $loE 'Pension' '=[@AdjSalary]*N([@PensionPct])/12' '£#,##0.00'
    Add-FormulaColumn $loE 'Benefits' '=(N([@Bonus])+N([@Healthcare])+N([@OtherBenefit]))/12' '£#,##0.00'
    Add-FormulaColumn $loE 'MonthlyCost' '=[@MonthlySalary]+[@EmployerNI]+[@Pension]+[@Benefits]' '£#,##0.00'
    foreach ($cn in 'StartDate','EndDate') { Set-Format $loE $cn 'dd/mm/yyyy' }
    foreach ($cn in 'Salary','Bonus','Healthcare','OtherBenefit') { Set-Format $loE $cn '£#,##0.00' }
    Set-Format $loE 'PensionPct' '0.0%'
    $wsP.Range('B4').Value2 = 'Monthly columns are per month while employed: salary after the pay review, employer NI above the weekly threshold, employer pension, and bonus and benefits spread over the year.'
    $wsP.Range('B4').Font.Italic = $true
    Log "Employees: $($emps.Count)"

    # ------------------------------------------------------------ 6. funding
    $wsF = $wb.Worksheets.Item('New Capital')
    foreach ($tn in 'NewCapital','NewCapitalRaw') { $t = Find-XlTable $wb $tn; if ($t) { $t.Delete() } }
    $wsF.Cells.Clear() | Out-Null
    $wsF.Name = 'Funding'
    Set-Title $wsF 'Funding - equity, loans and grants'
    $loF = New-Table $wsF 5 2 'Funding' @('FundingID','Scenario','Version','Source','Type','Frequency','StartDate','EndDate','Amount','InterestPct','RepayMonths','Description') @() $style
    $loFT = New-Table $wsF 5 (Next-Col $loF) 'FundingTypes' @('Type','Meaning') @(@('Equity','Share capital invested'), @('Loan','Borrowing, repaid with interest'), @('Grant','Money received that is not repaid')) $style
    foreach ($cn in 'StartDate','EndDate') { Set-Format $loF $cn 'dd/mm/yyyy' }
    Set-Format $loF 'Amount' '£#,##0.00'; Set-Format $loF 'InterestPct' '0.0%'
    Log 'Funding: empty (the sample New Capital row was dropped)'

    # ------------------------------------------------------------ 7. names and lists
    foreach ($nm in '_AcctGroup','_CostTypes','_NC','_TxCategory') { try { $wb.Names.Item($nm).Delete(); Log "  delete name $nm" } catch {} }
    $wb.Names.Item('Plan_End').RefersTo = "='Model Parameters Dashboard'!`$D`$6"
    $wb.Names.Item('OPENING_BANK').RefersTo = "='Model Parameters Dashboard'!`$D`$10"
    Log '  Plan_End and OPENING_BANK now point to the Model Parameters Dashboard (D6, D10)'
    foreach ($nm in @($wb.Names)) { if ("$($nm.RefersTo)" -match '#REF!' -and $nm.Name -notlike '*_xl*') { Log "  delete broken name $($nm.Name) ($($nm.RefersTo))"; $nm.Delete() } }

    $wsL = $wb.Worksheets.Item('Lists')
    $col = $wsL.Range('XFD4').End(-4159).Column + 1
    $lists = [ordered]@{
        '_Scenarios'    = '=Scenarios[Scenario]'
        '_EmpScenarios' = '=VSTACK("All",Scenarios[Scenario])'
        '_Frequencies'  = '=Frequencies[Frequency]'
        '_AccountIDs'   = '=Accounts[AccountID]'
        '_GroupIDs'     = '=AccountGroups[GroupID]'
        '_Sections'     = '=Sections[Section]'
        '_FundingTypes' = '=FundingTypes[Type]'
    }
    foreach ($kv in $lists.GetEnumerator()) {
        $L = Col-Letter $col
        $wsL.Range("${L}4").Value2 = [string]$kv.Key; $wsL.Range("${L}4").Font.Bold = $true
        $wsL.Range("${L}5").Formula2 = [string]$kv.Value
        try { $wb.Names.Item($kv.Key).RefersTo = "=Lists!`$$L`$5" } catch { $wb.Names.Add($kv.Key, "=Lists!`$$L`$5") | Out-Null }
        $col++
    }

    Set-ListValidation $tAccounts 'GroupID' '=_GroupIDs#'
    Set-ListValidation $tGroups 'Section' '=_Sections#'
    Set-ListValidation $loOH 'Scenario' '=_Scenarios#'
    Set-ListValidation $loOH 'AccountID' '=_AccountIDs#'
    Set-ListValidation $loOH 'SupplierID' '=_SupplierIDs#'
    Set-ListValidation $loOH 'Frequency' '=_Frequencies#'
    Set-ListValidation $loOH 'Currency' '=_Currencies#'
    Set-ListValidation $loE 'Scenario' '=_EmpScenarios#'
    Set-ListValidation $loF 'Scenario' '=_Scenarios#'
    Set-ListValidation $loF 'Type' '=_FundingTypes#'
    Set-ListValidation $loF 'Frequency' '=_Frequencies#'

    Mark-Inputs $tGroups @('GroupID','Name','Section')
    Mark-Inputs $tAccounts @('AccountID','Name','GroupID')
    Mark-Inputs $loOH @('OverheadID','Scenario','Version','AccountID','SupplierID','Description','Frequency','StartDate','EndDate','Amount','VatRate','Currency','PayDays')
    Mark-Inputs $loE @('EmployeeID','Name','Role','Scenario','StartDate','EndDate','Salary','Bonus','PensionPct','Healthcare','OtherBenefit')
    Mark-Inputs $loF @('FundingID','Scenario','Version','Source','Type','Frequency','StartDate','EndDate','Amount','InterestPct','RepayMonths','Description')
    foreach ($ws in $wsA, $wsO, $wsP, $wsF) { foreach ($lo in @($ws.ListObjects)) { $lo.Range.Columns.AutoFit() | Out-Null } }

    # ------------------------------------------------------------ 8. calculate and check
    foreach ($i in 1..2) { foreach ($ws in @($wb.Worksheets)) { $ws.Calculate() } }
    foreach ($tn in 'AccountGroups','Accounts','Overheads','Employees','Funding','Entities','Orders','Products') {
        $lo = Find-XlTable $wb $tn
        $v = $lo.DataBodyRange.Value2; $errs = 0
        foreach ($x in $v) { if ($x -is [int] -and $x -lt -2146820000) { $errs++ } }
        Log ("Check {0}: {1} rows, {2} error cells" -f $tn, $lo.ListRows.Count, $errs)
    }
    $tot = 0; foreach ($r in $ohs) { $tot += $r[9] }
    Log ("Overheads total {0:N2}" -f $tot)
    $lc = $wsL.Range('XFD5').End(-4159).Column
    Log "Lists sheet now has lists up to column $(Col-Letter $lc)"
}

$log | Out-File $logPath -Encoding utf8
