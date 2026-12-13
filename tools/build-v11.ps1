# Builds TACHE TOOL V11.xlsm from the V10 workbook, following docs/data-model-proposal.md.
# Re-runnable: each run starts again from a fresh copy of V10. V10 itself is never changed.
# Usage:  powershell -File tools\build-v11.ps1

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName Microsoft.VisualBasic
$root = Split-Path $PSScriptRoot -Parent
. "$PSScriptRoot\XlSession.ps1"

$src = Join-Path $root 'docs\TACHE TOOL V10_FOR CLAUDE.xlsm'
$dst = Join-Path $root 'TACHE TOOL V11.xlsm'
$logPath = Join-Path $root 'docs\v11-build-log.txt'
for ($try = 1; $try -le 5; $try++) {
    try { if (Test-Path $dst) { Remove-Item $dst -Force -ErrorAction Stop }; Copy-Item $src $dst -ErrorAction Stop; break }
    catch { if ($try -eq 5) { throw }; Start-Sleep -Seconds 3 }    # OneDrive can hold the file briefly while syncing
}

$log = New-Object System.Collections.Generic.List[string]
function Log($m) { $log.Add($m); Write-Host $m }

# ---------------------------------------------------------------- helpers
function Is-Blank($v) { return ($null -eq $v) -or ("$v".Trim() -eq '') }
function Txt($v) { if ($null -eq $v) { return '' } return "$v".Trim() }

# Writes headers + rows at (row, col) and turns them into a table. Returns the ListObject.
function New-Table($ws, [int]$row, [int]$col, [string]$name, [string[]]$headers, $rows, $style) {
    $n = [Math]::Max(1, $rows.Count)
    $arr = New-Object 'object[,]' ($n + 1), $headers.Count
    for ($c = 0; $c -lt $headers.Count; $c++) { $arr[0, $c] = $headers[$c] }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $v = $rows[$r][$c]
            if ($v -is [System.Management.Automation.PSObject]) { $v = $v.PSObject.BaseObject }   # COM can't take PowerShell wrappers
            $arr[($r + 1), $c] = $v
        }
    }
    $rng = $ws.Range($ws.Cells.Item($row, $col), $ws.Cells.Item($row + $n, $col + $headers.Count - 1))
    # Late-bound write: PowerShell's own COM binder sometimes refuses 2-D arrays here
    [Microsoft.VisualBasic.Interaction]::CallByName($rng, 'Value2', [Microsoft.VisualBasic.CallType]::Let, $arr) | Out-Null
    $lo = $ws.ListObjects.Add(1, $rng, [Type]::Missing, 1)
    $lo.Name = $name
    if ($style) { $lo.TableStyle = $style }
    return $lo
}

function Add-FormulaColumn($lo, [string]$name, [string]$formula, [string]$format) {
    # Columns are created with the table (adding one later would push into the table beside it)
    $lc = $lo.ListColumns.Item($name)
    $lc.DataBodyRange.Formula2 = $formula
    if ($format) { $lc.DataBodyRange.NumberFormat = $format }
    return $lc
}

function Set-Format($lo, [string]$col, [string]$format) { $lo.ListColumns.Item($col).DataBodyRange.NumberFormat = $format }

function Set-ListValidation($lo, [string]$col, [string]$source) {
    $r = $lo.ListColumns.Item($col).DataBodyRange
    $r.Validation.Delete()
    try {
        $r.Validation.Add(3, 1, 1, $source) | Out-Null     # xlValidateList
        $r.Validation.IgnoreBlank = $true
    } catch { Log "  WARNING: could not add validation '$source' to $($lo.Name)[$col]: $($_.Exception.Message)" }
}

function Next-Col($lo) { return $lo.Range.Column + $lo.Range.Columns.Count + 1 }

Invoke-Xl -Path $dst -Save -Script {
    param($xl, $wb)

    # ============================================================ 1. read V10 data
    $C37   = Get-XlTable $wb 'Customers37'
    $Supp  = Get-XlTable $wb 'Suppliers'
    $CustC = Get-XlTable $wb 'CustContracts'
    $SuppC = Get-XlTable $wb 'Supplier_Contract_Junction'
    $CTerm = Get-XlTable $wb 'CommercialTerms'
    $CStat = Get-XlTable $wb 'CustStatus'
    $Prod  = Get-XlTable $wb 'Products'
    $Elem  = Get-XlTable $wb 'Elements'
    $ETyp  = Get-XlTable $wb 'ElementTypes'
    $ESrc  = Get-XlTable $wb 'Element_Supplier_Junction'
    $Assy  = Get-XlTable $wb 'ProductAssy'
    $ORaw  = Get-XlTable $wb 'OrdersRaw'
    $OCalc = Get-XlTable $wb 'Orders'
    $OTyp  = Get-XlTable $wb 'OrderTypes'
    $RevS  = Get-XlTable $wb 'RevStatus'
    $TxT   = Get-XlTable $wb 'TxTypes'
    $style = (Find-XlTable $wb 'Customers37').TableStyle.Name
    Log "Read V10: $($C37.Count) entities, $($CustC.Count)+$($SuppC.Count) contract rows, $($Prod.Count) products, $($ESrc.Count) element sources, $($ORaw.Count)+$($OCalc.Count) order rows"

    # ============================================================ 2. entity types and entities
    $etypes = @(
        @('T01','Brokered','Customer'), @('T02','Key Account','Customer'), @('T03','International','Customer'), @('T04','Other','Customer'),
        @('T05','Manufacturer','Supplier'), @('T06','Overhead','Supplier'), @('T07','Debt Collector','Supplier'))
    $typeId = @{}; foreach ($t in $etypes) { $typeId["$($t[2])|$($t[1])"] = $t[0] }

    $suppByName = @{}; foreach ($s in $Supp) { $suppByName[(Txt $s.Name)] = $s }
    $entities = New-Object System.Collections.Generic.List[object]
    $entByName = @{}
    foreach ($e in $C37) {
        $name = Txt $e.Name; $rel = Txt $e.Relationship
        if ((Is-Blank $name) -or (Is-Blank $rel)) { Log "  drop entity (incomplete): $($e.ID) '$name'"; continue }
        if ($entByName.ContainsKey($name)) { Log "  drop entity (duplicate name): $($e.ID) '$name'"; continue }
        if ($rel -eq 'Supplier') {
            $s = $suppByName[$name]
            $id = if ($s) { Txt $s.ID } else { Txt $e.ID }
            $tid = if ($s) { $typeId["Supplier|$(Txt $s.Type)"] } else { '' }
        } else {
            $id = Txt $e.ID
            $tid = $typeId["Customer|$(Txt $e.Type)"]
        }
        $row = @($id, $name, $rel, $tid, (Txt $e.Status))
        $entities.Add($row); $entByName[$name] = @{ ID = $id; Rel = $rel; Currency = (Txt $e.Currency) }
    }
    Log "Entities kept: $($entities.Count)"

    # ============================================================ 3. terms, parameters, contracts
    $termTypes = @(@('TT01','Fee'), @('TT02','Payment'), @('TT03','Penalty'), @('TT04','Returns'), @('TT05','Interest'), @('TT06','Period'), @('TT07','Currency'))
    $ttId = @{}; foreach ($t in $termTypes) { $ttId[$t[1]] = $t[0] }

    # Library definition per V10 term name: new type, applies-to, parameter names and units (blank name = unused slot)
    $lib = @{
        'Payment Terms'         = @{ Type='Payment';  Applies='All';      P=@(@('Days to pay','days'),@('',''),@('','')) }
        'Trading currency'      = @{ Type='Currency'; Applies='All';      P=@(@('Currency','text'),@('',''),@('','')) }
        'Late Payment Interest' = @{ Type='Interest'; Applies='Customer'; P=@(@('Days to start','days'),@('Interest rate','%'),@('','')) }
        'Unit Fee'              = @{ Type='Fee';      Applies='Customer'; P=@(@('Amount per unit','£'),@('Unit name','text'),@('','')) }
        'Std Returns'           = @{ Type='Returns';  Applies='Customer'; P=@(@('Max returns','%'),@('Return window','days'),@('','')) }
        'Free flowers'          = @{ Type='Interest'; Applies='Customer'; P=@(@('Type','text'),@('How many','number'),@('Colour','text')) }
    }
    $descByName = @{}; foreach ($t in $CTerm) { $descByName[(Txt $t.Name)] = Txt $t.Description }

    function Norm-Value($v, $unit) {
        if (Is-Blank $v) { return $null }
        if ($unit -eq '%') { $d = [double]$v; if ($d -gt 1) { $d = $d / 100 }; return $d }
        if ($unit -in 'days','number','£') { return [double]$v }
        return (Txt $v)
    }
    function Fmt-Value($v, $unit) {
        switch ($unit) { '%' { return ('{0:0.##}%' -f ($v * 100)) } 'days' { return "$v days" } '£' { return ('£{0:0.00}' -f $v) } default { return "$v" } }
    }

    # Collect contract rows: entity id, base term name, normalised values, source order
    $raw = New-Object System.Collections.Generic.List[object]
    $order = 0
    foreach ($c in $CustC) { $order++; $raw.Add(@{ Entity=(Txt $c.Customer); Term=(Txt $c.Term); V=@($c.P1Amnt,$c.P2Amnt,$c.P3Amnt); Src=(Txt $c.ID); Ord=$order }) }
    foreach ($c in $SuppC) { $order++; $raw.Add(@{ Entity=(Txt $c.Supplier); Term=(Txt $c.Term); V=@($c.P1Amnt,$c.P2Amnt,$c.P3Amnt); Src=(Txt $c.ID); Ord=$order }) }

    $variants = [ordered]@{}      # key -> @{ Base; Values; Name }
    $links = @{}                  # "entityId|base" -> @{ Key; Ord }  (newest wins per entity and base term)
    foreach ($r in $raw) {
        $ent = $entByName[$r.Entity]
        if (-not $ent) { Log "  drop contract row $($r.Src): entity '$($r.Entity)' not kept"; continue }
        $baseKey = ($lib.Keys | Where-Object { $_ -ieq $r.Term }) | Select-Object -First 1
        if (-not $baseKey) { Log "  drop contract row $($r.Src): term '$($r.Term)' has no defined values"; continue }
        $def = $lib[$baseKey]
        $vals = @(); $ok = $false
        for ($i = 0; $i -lt 3; $i++) {
            if (Is-Blank $def.P[$i][0]) { $vals += $null; continue }
            $nv = Norm-Value $r.V[$i] $def.P[$i][1]; $vals += $nv; if ($null -ne $nv) { $ok = $true }
        }
        if (-not $ok) { Log "  drop contract row $($r.Src): '$($r.Term)' has no parameter values"; continue }
        if ($baseKey -eq 'Trading currency' -and $ent.Currency -and $ent.Currency -ne $vals[0]) { $vals[0] = $ent.Currency }
        $vkey = "$baseKey|" + ($vals -join '|')
        if (-not $variants.Contains($vkey)) {
            $parts = @(); for ($i = 0; $i -lt 3; $i++) { if ($null -ne $vals[$i]) { $parts += (Fmt-Value $vals[$i] $def.P[$i][1]) } }
            $variants[$vkey] = @{ Base=$baseKey; Values=$vals; Name=("$baseKey - " + ($parts -join ', ')) }
        }
        $lk = "$($ent.ID)|$baseKey"
        if ($links.ContainsKey($lk)) { Log "  entity $($ent.ID) '$($r.Entity)' has more than one '$baseKey' term - keeping the newest ($($r.Src))" }
        $links[$lk] = @{ Key=$vkey; Ord=$r.Ord; Entity=$ent.ID }
    }
    # Entities with a currency but no currency contract row (the USD customers)
    foreach ($kv in $entByName.GetEnumerator()) {
        $ent = $kv.Value
        if ($ent.Currency -and -not $links.ContainsKey("$($ent.ID)|Trading currency")) {
            $vkey = "Trading currency|$($ent.Currency)||"
            if (-not $variants.Contains($vkey)) { $variants[$vkey] = @{ Base='Trading currency'; Values=@($ent.Currency,$null,$null); Name="Trading currency - $($ent.Currency)" } }
            $links["$($ent.ID)|Trading currency"] = @{ Key=$vkey; Ord=999999; Entity=$ent.ID }
            Log "  linked $($ent.ID) '$($kv.Key)' to 'Trading currency - $($ent.Currency)' from its entity currency"
        }
    }

    $terms = New-Object System.Collections.Generic.List[object]
    $params = New-Object System.Collections.Generic.List[object]
    $termIdByKey = @{}; $i = 0; $p = 0
    foreach ($kv in $variants.GetEnumerator()) {
        $i++; $tid = 'CT{0:000}' -f $i; $termIdByKey[$kv.Key] = $tid
        $v = $kv.Value; $def = $lib[$v.Base]
        $terms.Add(@($tid, $ttId[$def.Type], $def.Applies, $v.Name, $descByName[$v.Base]))
        for ($j = 0; $j -lt 3; $j++) {
            if ($null -ne $v.Values[$j]) { $p++; $params.Add(@(('TP{0:0000}' -f $p), $tid, $def.P[$j][0], $v.Values[$j], $def.P[$j][1])) }
        }
    }
    $contracts = New-Object System.Collections.Generic.List[object]; $k = 0
    foreach ($l in ($links.Values | Sort-Object { $_.Entity }, { $_.Ord })) { $k++; $contracts.Add(@(('ET{0:0000}' -f $k), $l.Entity, $termIdByKey[$l.Key])) }
    Log "Terms: $($terms.Count) commercial terms, $($params.Count) parameters, $($contracts.Count) entity-term links"
    foreach ($t in $terms) { Log "  $($t[0]) $($t[3])" }
    Log "  V10 terms with no values anywhere (not carried over): Invoice Fee, Upfront Payment, Chinese Supply"

    # ============================================================ 4. elements, sources, products
    $elements = New-Object System.Collections.Generic.List[object]; $elemIdByName = @{}
    foreach ($e in $Elem) {
        if ((Is-Blank $e.Name) -or (Is-Blank $e.Type)) { Log "  drop element (incomplete): $($e.ELEMENT_ID)"; continue }
        $elements.Add(@((Txt $e.ELEMENT_ID), (Txt $e.Type), (Txt $e.Name), (Txt $e.Description), (Txt $e.Status)))
        $elemIdByName[(Txt $e.Name)] = Txt $e.ELEMENT_ID
    }
    $sources = New-Object System.Collections.Generic.List[object]; $elemWithSource = @{}
    foreach ($s in $ESrc) {
        $eid = $elemIdByName[(Txt $s.Element)]; $sup = $entByName[(Txt $s.Supplier)]
        $why = @()
        if (-not $eid) { $why += 'element missing' }
        if (-not $sup -or $sup.Rel -ne 'Supplier') { $why += 'supplier missing' }
        if (Is-Blank $s.Currency) { $why += 'no currency' }
        if ((Is-Blank $s.CostQ1) -or ([double]$s.CostQ1 -le 0)) { $why += 'no cost' }
        if ($why) { Log "  drop element source $($s.ID) ($($s.Element) / $($s.Supplier)): $($why -join ', ')"; continue }
        $sources.Add(@((Txt $s.ID), $eid, $sup.ID, $s.LeadTime, (Txt $s.Currency), $s.Q1, $s.CostQ1, $s.Q2, $s.CostQ2, $s.Q3, $s.CostQ3, (Txt $s.Status)))
        if ((Txt $s.Status) -eq 'Active') { $elemWithSource[$eid] = $true }
    }
    # Product lines from ProductAssy, keyed by product name
    $linesByProduct = @{}
    foreach ($a in $Assy) {
        $pn = Txt $a.Product; $eid = $elemIdByName[(Txt $a.Element)]
        if (-not $linesByProduct.ContainsKey($pn)) { $linesByProduct[$pn] = New-Object System.Collections.Generic.List[object] }
        $linesByProduct[$pn].Add(@{ Src=(Txt $a.PID); Elem=$eid; ElemName=(Txt $a.Element) })
    }
    $products = New-Object System.Collections.Generic.List[object]; $prodIdByName = @{}; $dropped = 0
    foreach ($pr in $Prod) {
        $pn = Txt $pr.Name; $m = $pr.Margin
        $lines = $linesByProduct[$pn]
        $complete = ($pn -and $pn -ne '#VALUE!' -and -not (Is-Blank $m) -and $lines -and ($lines | Where-Object { -not $_.Elem -or -not $elemWithSource[$_.Elem] }).Count -eq 0)
        if (-not $complete) { $dropped++; continue }
        if ($prodIdByName.ContainsKey($pn)) { Log "  drop product (duplicate name): $($pr.PRD_ID) '$pn'"; continue }
        $md = [double]$m; if ($md -gt 1) { Log "  product $($pr.PRD_ID) '$pn': margin $md read as $($md/100)"; $md = $md / 100 }
        $products.Add(@((Txt $pr.PRD_ID), $pn, (Txt $pr.Description), $md, $(if (Is-Blank $pr.'Opening Stock') { 0 } else { $pr.'Opening Stock' }), $(if (Is-Blank $pr.Status) { 'Active' } else { Txt $pr.Status })))
        $prodIdByName[$pn] = Txt $pr.PRD_ID
    }
    Log "Products kept: $($products.Count) ($(($products | ForEach-Object { "$($_[0]) $($_[1])" }) -join '; ')); dropped as incomplete: $dropped"
    $prodElems = New-Object System.Collections.Generic.List[object]; $q = 0
    foreach ($pr in $products) {
        foreach ($l in $linesByProduct[$pr[1]]) { $q++; $prodElems.Add(@(('PE{0:000}' -f $q), $pr[0], $l.Elem, 1)) }
    }

    # ============================================================ 5. orders
    $orders = New-Object System.Collections.Generic.List[object]
    function Contract-Value($entId, $base, $idx) {
        $l = $links["$entId|$base"]; if (-not $l) { return $null }
        return $variants[$l.Key].Values[$idx]
    }
    function Add-Order($date, $type, $status, $freq, $desc, $custName, $prodName, $qty, $unitFee, $licence, $srcTag) {
        $c = $entByName[$custName]; $prodId = $prodIdByName[$prodName]
        $why = @()
        if (Is-Blank $date) { $why += 'no date' }; if (-not $c) { $why += "customer '$custName' not kept" }
        if (-not $prodId) { $why += "product '$prodName' not kept" }; if ((Is-Blank $qty) -or -not ("$qty" -as [double])) { $why += 'no quantity' }
        if ($why) { Log "  drop order $srcTag : $($why -join ', ')"; return }
        $retPct = Contract-Value $c.ID 'Std Returns' 0; $retDays = Contract-Value $c.ID 'Std Returns' 1
        $retOn = ($type -eq 'Sale') -and ($null -ne $retPct)
        $n = $orders.Count + 1
        $orders.Add(@(('O{0:000}' -f $n), [double]$date, $type, $status, '', $freq, 1, $desc, $c.ID, $prodId, [double]$qty, 'GBP', 0,
            $false, $null, $false, $null, 0,
            $retOn, $(if ($retOn) { $retPct } else { $null }), $(if ($retOn) { $retDays } else { $null }),
            $unitFee, $(if ($unitFee) { '£/unit' } else { '' }), $licence, $(if ($licence) { '%' } else { '' }), 'Active'))
        Log "  order O$('{0:000}' -f $n) <- $srcTag ($custName, $prodName, $qty, $type)"
    }
    foreach ($o in $OCalc) {
        if ((Txt $o.ID) -eq 'O005') {   # the one real order saved by the form
            $fee = if ("$($o.'Fees Unit')" -as [double]) { [double]$o.'Fees Unit' / [double]$o.Quantity } else { 0 }
            $lic = if ("$($o.'Licence Fee')" -as [double]) { [double]$o.'Licence Fee' / 100 } else { 0 }
            Add-Order $o.'Order Date' 'Sale' (Txt $o.Status) 'Lump-Sum' (Txt $o.Description) (Txt $o.Customer) (Txt $o.'Product Ordered') $o.Quantity $fee $lic 'Orders O005'
        } else { Log "  drop order Orders $($o.ID): test row written over formulas" }
    }
    foreach ($o in $ORaw) {
        $type = if (Is-Blank $o.Type) { 'Sale' } else { Txt $o.Type }
        $status = if (Is-Blank $o.Status) { 'Ordered' } else { Txt $o.Status }
        $fee = if ("$($o.'Fees Unit')" -as [double] -and ("$($o.Qty)" -as [double])) { [double]$o.'Fees Unit' / [double]$o.Qty } else { 0 }
        Add-Order $o.'Order Date' $type $status 'Lump-Sum' '' (Txt $o.Customer) (Txt $o.'Product Ordered') $o.Qty $fee 0 "OrdersRaw $($o.ID)"
    }

    # ============================================================ 6. move old tables out of the way
    $oldSheets = 'Entities','Customer','Supplier','Commercial Terms','Product','Orders'
    foreach ($sn in $oldSheets) {
        $ws = $wb.Worksheets.Item($sn)
        foreach ($t in @($ws.ListObjects)) { $t.Name = 'old_' + $t.Name }
        $ws.Name = 'old_' + $sn
    }
    $anchor = $wb.Worksheets.Item('old_Entities')

    function New-Sheet($name, $title, $after) {
        $ws = $wb.Worksheets.Add([Type]::Missing, $after)
        $ws.Name = $name
        $ws.Cells.Item(2, 2).Value2 = $title
        $ws.Cells.Item(2, 2).Font.Size = 16; $ws.Cells.Item(2, 2).Font.Bold = $true
        $ws.Cells.Item(3, 2).Value2 = 'Bold blue headers are inputs; the other columns are calculated. IDs are stored values - never renumber them.'
        $ws.Cells.Item(3, 2).Font.Italic = $true
        return $ws
    }
    function Mark-Inputs($lo, [string[]]$cols) { foreach ($c in $cols) { $h = $lo.HeaderRowRange.Cells.Item(1, $lo.ListColumns.Item($c).Index); $h.Font.Bold = $true; $h.Font.Color = 0xA05000 } }

    # ============================================================ 7. Entities sheet
    $wsE = New-Sheet 'Entities' 'Entities - customers and suppliers' $anchor
    $loEnt = New-Table $wsE 5 2 'Entities' @('EntityID','Name','Relationship','TypeID','Status','Type','Currency','PaymentDays') $entities $style
    $c = Next-Col $loEnt
    $loET = New-Table $wsE 5 $c 'EntityTypes' @('TypeID','Type','Relationship') $etypes $style
    $c = Next-Col $loET
    $loRel = New-Table $wsE 5 $c 'Relationships' @('Relationship') @(,@('Customer')) $style
    $loRel.ListRows.Add() | Out-Null; $loRel.DataBodyRange.Cells.Item(2, 1).Value2 = 'Supplier'
    $c = Next-Col $loRel
    $loES = New-Table $wsE 5 $c 'EntityStatus' @('Status') ($CStat | ForEach-Object { ,@((Txt $_.Status)) }) $style

    # ============================================================ 8. Commercial Terms sheet
    $wsT = New-Sheet 'Commercial Terms' 'Commercial terms and contracts' $wsE
    $loCT = New-Table $wsT 5 2 'CommercialTerms' @('TermID','TermTypeID','AppliesTo','Name','Description','TermType','Parameters') $terms $style
    $c = Next-Col $loCT
    $loTP = New-Table $wsT 5 $c 'TermParameters' @('TermParamID','TermID','ParameterName','ParameterValue','Unit','Term') $params $style
    $c = Next-Col $loTP
    $loEC = New-Table $wsT 5 $c 'EntityContracts' @('ContractTermID','EntityID','TermID','Entity','Term','TermType') $contracts $style
    $c = Next-Col $loEC
    $loTT = New-Table $wsT 5 $c 'TermTypes' @('TermTypeID','TermType') $termTypes $style
    $c = Next-Col $loTT
    $loAT = New-Table $wsT 5 $c 'AppliesTo' @('Applies To') @(@('Customer'), @('Supplier'), @('All')) $style
    $loUnit = New-Table $wsT 5 ((Next-Col $loAT)) 'ParamUnits' @('Unit') @(@('%'), @('days'), @('£'), @('number'), @('text')) $style

    # ============================================================ 9. Product sheet
    $wsP = New-Sheet 'Product' 'Products, elements and element sources' $wsT
    $loPr = New-Table $wsP 5 2 'Products' @('ProductID','Name','Description','Margin','OpeningStock','Status','BaseCost','SSP','LeadTime','PayTerms','Elements') $products $style
    $c = Next-Col $loPr
    $loPE = New-Table $wsP 5 $c 'ProductElements' @('ProductElementID','ProductID','ElementID','QtyPerProduct','Product','Element','SourceID','Supplier','UnitCost','LineCost','LeadTime','PayDays') $prodElems $style
    $c = Next-Col $loPE
    $loEl = New-Table $wsP 5 $c 'Elements' @('ElementID','Type','Name','Description','Status','Sources') $elements $style
    $c = Next-Col $loEl
    $loSrc = New-Table $wsP 5 $c 'ElementSources' @('SourceID','ElementID','SupplierID','LeadTime','Currency','Q1','CostQ1','Q2','CostQ2','Q3','CostQ3','Status','Element','Supplier','CostQ1GBP') $sources $style
    $c = Next-Col $loSrc
    $loETy = New-Table $wsP 5 $c 'ElementTypes' @('Type') ($ETyp | ForEach-Object { ,@((Txt $_.Type)) }) $style

    # ============================================================ 10. Orders sheet
    $wsO = New-Sheet 'Orders' 'Orders - sales and returns' $wsP
    $orderInputs = @('ID','Order Date','Type','Status','Version','Order Freq','Repeats','Description','Customer ID','Product ID','Quantity','Currency','Discount',
        'SP Override','OR Sell Price','Del Override','OR Del Date','Shipment Offset','Returns Enabled','Returns Pct','Returns Days','Unit Fee','Unit Fee Basis','Licence Fee','Licence Basis','Entry Status')
    $orderCalcs = @('Customer','Cust Type','Product Ordered','RepCat','Sign','OrderMnth','Rate','SP Full','SP Disc','Order Value','Returns Value','Order Cost',
        'Unit Fees','Licence Amount','Gross Profit','Delivery date','Delivery Mnth','Shipment Date','Shipment Mnth','Latest Returns Date',
        'Customer Settlement Date','Customer Settlement Mnth','Purchase Inv date','Purchase Invoice Mnth','Purchase Settlement Date','Purchase Settlement Mnth','FXRate2GBP')
    $loOr = New-Table $wsO 5 2 'Orders' ($orderInputs + $orderCalcs) $orders $style
    $c = Next-Col $loOr
    $loOT = New-Table $wsO 5 $c 'OrderTypes' @('OrderType') ($OTyp | ForEach-Object { ,@((Txt $_.OrderType)) }) $style
    $loRS = New-Table $wsO 5 (Next-Col $loOT) 'RevStatus' @('Status','RepType') ($RevS | ForEach-Object { $rt = Txt $_.RepType; if ((Txt $_.Status) -eq 'LTF' -and -not $rt) { $rt = 'Forecast' }; ,@((Txt $_.Status), $rt) })   # LTF (latest thinking forecast) is a Forecast - decided 28/11/2026 $style
    $loTx = New-Table $wsO 5 (Next-Col $loRS) 'TxTypes' @('Tx Type') ($TxT | ForEach-Object { ,@((Txt $_.'Tx Type')) }) $style
    $loFB = New-Table $wsO 5 (Next-Col $loTx) 'FeeBasis' @('Basis','Meaning') @(@('£/unit','Amount per unit sold'), @('%','Percentage of order value')) $style

    # ============================================================ 11. delete the old sheets
    foreach ($sn in $oldSheets) { $wb.Worksheets.Item('old_' + $sn).Delete() }
    Log "Old sheets removed: $($oldSheets -join ', ')"

    # ============================================================ 12. names: tidy, parameters, lists, TERMVALUE
    $dash = $wb.Worksheets.Item('Model Parameters Dashboard')
    $keep = @('_Customers','_Suppliers','_CustType','_SuppTypes','_Status','_Relationships','_CTerms','_CTType','_Products','_Elements',
              '_ElementTypes','_MatchedElements','_RevStatus','_TxType','_OrderTypes','_PlanStart','_RepDate','_RepMonth')
    foreach ($n in @($wb.Names)) {
        $nm = $n.Name; $ref = "$($n.RefersTo)"
        if ($nm -like '_xl*' -or $nm -like '*!_xl*') { continue }
        if (($keep -contains $nm) -and $ref -notmatch '\.xls|https?://') { continue }   # re-pointed below, not deleted
        if ($ref -match '\.xls|https?://') { Log "  delete name $nm (points to another workbook)"; $n.Delete(); continue }
        if ($ref -match '#REF!') { Log "  delete name $nm (broken: $ref)"; $n.Delete(); continue }
    }
    foreach ($nm in 'DebtorDays','_GrossMargin','PLAN_START','_REV') { try { $wb.Names.Item($nm).Delete(); Log "  delete name $nm" } catch {} }
    $linksList = $wb.LinkSources(1)     # xlExcelLinks
    if ($linksList) { foreach ($l in $linksList) { $wb.BreakLink($l, 1); Log "  broke external link to $l" } }
    function Set-Name($nm, $refersTo) {
        try { $wb.Names.Item($nm).RefersTo = $refersTo } catch { $wb.Names.Add($nm, $refersTo) | Out-Null }
    }
    # Parameters were defined only for the Dashboard sheet, so every other sheet got #NAME?. Make them workbook-wide.
    foreach ($n in @($dash.Names)) {
        $short = ($n.Name -split '!')[-1]
        if ($short -eq 'Print_Area') { continue }
        $ref = $n.RefersTo
        $n.Delete()
        if ($short -eq '_GrossMargin') { Log "  delete name _GrossMargin (no longer used)"; continue }
        Set-Name $short $ref
        Log "  name $short is now workbook-wide ($ref)"
    }
    foreach ($cell in @($dash.UsedRange.Cells)) { if ($cell.HasFormula) { $cell.Formula2 = [string]$cell.Formula2 } }
    Set-Name '_PlanStart' "='Model Parameters Dashboard'!`$D`$4"
    Set-Name '_RepDate'   "='Model Parameters Dashboard'!`$D`$7"
    Set-Name '_RepMonth'  "='Model Parameters Dashboard'!`$D`$8"
    Log "  _PlanStart, _RepDate, _RepMonth now point to the Model Parameters Dashboard"
    # Product Margin row is no longer used
    $dash.Range('B19:F19').ClearContents()
    # New general parameters
    $dash.Range('B39').Value2 = 'General'; $dash.Range('B39').Font.Bold = $true
    $gen = @(@(40,'Reporting Currency','GBP','','Currency used for reports','ReportingCurrency'),
             @(41,'VAT Rate',0.2,'%','Standard rate of VAT on costs and revenues','VatRate'),
             @(42,'Marketing Spend',0,'%','Percentage of revenue spent on marketing','MarketingSpendPct'))
    foreach ($g in $gen) {
        foreach ($pair in @(@(2, $g[1]), @(4, $g[2]), @(5, $g[3]), @(6, $g[4]))) {
            [Microsoft.VisualBasic.Interaction]::CallByName($dash.Cells.Item($g[0], $pair[0]), 'Value2', [Microsoft.VisualBasic.CallType]::Let, $pair[1]) | Out-Null
        }
        if ($g[3] -eq '%') { $dash.Cells.Item($g[0], 4).NumberFormat = '0.0%' }
        Set-Name $g[5] ("='Model Parameters Dashboard'!`$D`$" + $g[0])
    }

    # ============================================================ 13. calculated columns
    # Terms first: TERMVALUE needs EntityContracts[TermType]
    Add-FormulaColumn $loCT 'TermType' '=XLOOKUP([@TermTypeID],TermTypes[TermTypeID],TermTypes[TermType],"")' | Out-Null
    Add-FormulaColumn $loCT 'Parameters' '=COUNTIFS(TermParameters[TermID],[@TermID])' '0' | Out-Null
    Add-FormulaColumn $loTP 'Term' '=XLOOKUP([@TermID],CommercialTerms[TermID],CommercialTerms[Name],"")' | Out-Null
    Add-FormulaColumn $loEC 'Entity' '=XLOOKUP([@EntityID],Entities[EntityID],Entities[Name],"")' | Out-Null
    Add-FormulaColumn $loEC 'Term' '=XLOOKUP([@TermID],CommercialTerms[TermID],CommercialTerms[Name],"")' | Out-Null
    Add-FormulaColumn $loEC 'TermType' '=XLOOKUP([@TermID],CommercialTerms[TermID],CommercialTerms[TermType],"")' | Out-Null

    # TERMVALUE(entity, termType, parameter) - the value of a parameter in an entity's contract
    Set-Name 'TERMVALUE' ('=LAMBDA(entity,termType,param,LET(t,FILTER(EntityContracts[TermID],(EntityContracts[EntityID]=entity)*(EntityContracts[TermType]=termType),""),' +
        'v,FILTER(TermParameters[ParameterValue],ISNUMBER(XMATCH(TermParameters[TermID],t))*(TermParameters[ParameterName]=param),""),INDEX(v,1)))')
    $wb.Names.Item('TERMVALUE').Comment = "TERMVALUE(entityID, termType, parameterName): a parameter value from an entity's contract, or blank"

    # Entities
    Add-FormulaColumn $loEnt 'Type' '=XLOOKUP([@TypeID],EntityTypes[TypeID],EntityTypes[Type],"")' | Out-Null
    Add-FormulaColumn $loEnt 'Currency' '=LET(c,TERMVALUE([@EntityID],"Currency","Currency"),IF(c="",ReportingCurrency,c))' | Out-Null
    Add-FormulaColumn $loEnt 'PaymentDays' '=TERMVALUE([@EntityID],"Payment","Days to pay")' '0' | Out-Null
    $lists = [ordered]@{
        '_Customers'      = '=SORT(FILTER(Entities[Name],Entities[Relationship]="Customer"))'
        '_Suppliers'      = '=SORT(FILTER(Entities[Name],Entities[Relationship]="Supplier"))'
        '_CustomerIDs'    = '=FILTER(Entities[EntityID],Entities[Relationship]="Customer")'
        '_SupplierIDs'    = '=FILTER(Entities[EntityID],Entities[Relationship]="Supplier")'
        '_EntityIDs'      = '=Entities[EntityID]'
        '_EntityTypeIDs'  = '=EntityTypes[TypeID]'
        '_CustType'       = '=FILTER(EntityTypes[Type],EntityTypes[Relationship]="Customer")'
        '_SuppTypes'      = '=FILTER(EntityTypes[Type],EntityTypes[Relationship]="Supplier")'
        '_Status'         = '=EntityStatus[Status]'
        '_Relationships'  = '=Relationships[Relationship]'
        '_CTerms'         = '=CommercialTerms[Name]'
        '_TermIDs'        = '=CommercialTerms[TermID]'
        '_CTType'         = '=TermTypes[TermType]'
        '_TermTypeIDs'    = '=TermTypes[TermTypeID]'
        '_ParamUnits'     = '=ParamUnits[Unit]'
        '_AppliesTo'      = '=AppliesTo[Applies To]'
        '_Products'       = '=Products[Name]'
        '_ProductIDs'     = '=Products[ProductID]'
        '_Elements'       = '=Elements[Name]'
        '_ElementIDs'     = '=Elements[ElementID]'
        '_ElementTypes'   = '=ElementTypes[Type]'
        '_MatchedElements'= '=UNIQUE(ElementSources[Element])'
        '_RevStatus'      = '=RevStatus[Status]'
        '_TxType'         = '=TxTypes[Tx Type]'
        '_OrderTypes'     = '=OrderTypes[OrderType]'
        '_FeeBasis'       = '=FeeBasis[Basis]'
    }
    # Element sources and elements
    Add-FormulaColumn $loSrc 'Element' '=XLOOKUP([@ElementID],Elements[ElementID],Elements[Name],"")' | Out-Null
    Add-FormulaColumn $loSrc 'Supplier' '=XLOOKUP([@SupplierID],Entities[EntityID],Entities[Name],"")' | Out-Null
    Add-FormulaColumn $loSrc 'CostQ1GBP' '=[@CostQ1]*XLOOKUP([@Currency],AppliedFx[Curr],AppliedFx[RatetoGBP],1)' '£#,##0.0000' | Out-Null
    Add-FormulaColumn $loEl 'Sources' '=COUNTIFS(ElementSources[ElementID],[@ElementID],ElementSources[Status],"Active")' '0' | Out-Null
    # Product elements: the most expensive active source is used (ties: lowest SourceID)
    Add-FormulaColumn $loPE 'Product' '=XLOOKUP([@ProductID],Products[ProductID],Products[Name],"")' | Out-Null
    Add-FormulaColumn $loPE 'Element' '=XLOOKUP([@ElementID],Elements[ElementID],Elements[Name],"")' | Out-Null
    Add-FormulaColumn $loPE 'SourceID' '=LET(s,FILTER(ElementSources[SourceID],(ElementSources[ElementID]=[@ElementID])*(ElementSources[Status]="Active"),""),IF(INDEX(s,1)="","",INDEX(SORTBY(s,XLOOKUP(s,ElementSources[SourceID],ElementSources[CostQ1GBP]),-1,s,1),1)))' | Out-Null
    Add-FormulaColumn $loPE 'Supplier' '=XLOOKUP([@SourceID],ElementSources[SourceID],ElementSources[Supplier],"")' | Out-Null
    Add-FormulaColumn $loPE 'UnitCost' '=IF([@SourceID]="",NA(),XLOOKUP([@SourceID],ElementSources[SourceID],ElementSources[CostQ1GBP]))' '£#,##0.0000' | Out-Null
    Add-FormulaColumn $loPE 'LineCost' '=[@UnitCost]*[@QtyPerProduct]' '£#,##0.0000' | Out-Null
    Add-FormulaColumn $loPE 'LeadTime' '=IF([@SourceID]="",0,XLOOKUP([@SourceID],ElementSources[SourceID],ElementSources[LeadTime]))' '0' | Out-Null
    Add-FormulaColumn $loPE 'PayDays' '=IF([@SourceID]="",0,N(XLOOKUP(XLOOKUP([@SourceID],ElementSources[SourceID],ElementSources[SupplierID]),Entities[EntityID],Entities[PaymentDays],0)))' '0' | Out-Null
    # Products (scenario adjustments SP_Adjust / CP_Adjust are applied on the Sales and COGS sheets, not here)
    Add-FormulaColumn $loPr 'BaseCost' '=SUMIFS(ProductElements[LineCost],ProductElements[ProductID],[@ProductID])' '£#,##0.0000' | Out-Null
    Add-FormulaColumn $loPr 'SSP' '=IF([@Margin]<1,[@BaseCost]/(1-[@Margin]),NA())' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loPr 'LeadTime' '=MAXIFS(ProductElements[LeadTime],ProductElements[ProductID],[@ProductID])' '0' | Out-Null
    Add-FormulaColumn $loPr 'PayTerms' '=MINIFS(ProductElements[PayDays],ProductElements[ProductID],[@ProductID])' '0' | Out-Null
    Add-FormulaColumn $loPr 'Elements' '=COUNTIFS(ProductElements[ProductID],[@ProductID])' '0' | Out-Null
    # Orders - names used by the Sales/COGS sheets are kept: ID, Customer, Description, Status, Cust Type, Order Value, Order Cost, Order Date
    $mn = '(YEAR({0})-YEAR(_PlanStart))*12+MONTH({0})-1'
    Add-FormulaColumn $loOr 'Customer' '=XLOOKUP([@[Customer ID]],Entities[EntityID],Entities[Name],"")' | Out-Null
    Add-FormulaColumn $loOr 'Cust Type' '=XLOOKUP([@[Customer ID]],Entities[EntityID],Entities[Type],"Unclassified")' | Out-Null
    Add-FormulaColumn $loOr 'Product Ordered' '=XLOOKUP([@[Product ID]],Products[ProductID],Products[Name],"")' | Out-Null
    Add-FormulaColumn $loOr 'RepCat' '=XLOOKUP([@Status],RevStatus[Status],RevStatus[RepType],"")' | Out-Null
    Add-FormulaColumn $loOr 'Sign' '=IF([@Type]="Return",-1,1)' '0' | Out-Null
    Add-FormulaColumn $loOr 'OrderMnth' ('=' + ($mn -f '[@[Order Date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'Rate' '=XLOOKUP([@[Product ID]],Products[ProductID],Products[BaseCost],NA())' '£#,##0.0000' | Out-Null
    Add-FormulaColumn $loOr 'SP Full' '=XLOOKUP([@[Product ID]],Products[ProductID],Products[SSP],NA())' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'SP Disc' '=IF([@[SP Override]]=TRUE,[@[OR Sell Price]],[@[SP Full]]*(1-[@Discount]))' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Order Value' '=[@Quantity]*[@[SP Disc]]*[@Sign]' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Returns Value' '=IF(AND([@[Returns Enabled]]=TRUE,[@Type]="Sale"),[@[Order Value]]*N([@[Returns Pct]]),0)' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Order Cost' '=[@Quantity]*[@Rate]*[@Sign]' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Unit Fees' '=IF([@[Unit Fee Basis]]="%",[@[Order Value]]*N([@[Unit Fee]]),[@Quantity]*N([@[Unit Fee]])*[@Sign])' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Licence Amount' '=IF([@[Licence Basis]]="£/unit",[@Quantity]*N([@[Licence Fee]])*[@Sign],([@[Order Value]]-[@[Returns Value]])*N([@[Licence Fee]]))' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Gross Profit' '=[@[Order Value]]-[@[Returns Value]]-[@[Order Cost]]-[@[Unit Fees]]-[@[Licence Amount]]' '£#,##0.00' | Out-Null
    Add-FormulaColumn $loOr 'Delivery date' '=IF([@[Del Override]]=TRUE,[@[OR Del Date]],[@[Order Date]]+XLOOKUP([@[Product ID]],Products[ProductID],Products[LeadTime],0))' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Delivery Mnth' ('=' + ($mn -f '[@[Delivery date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'Shipment Date' '=[@[Delivery date]]+N([@[Shipment Offset]])' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Shipment Mnth' ('=' + ($mn -f '[@[Shipment Date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'Latest Returns Date' '=IF([@[Returns Enabled]]=TRUE,[@[Shipment Date]]+N([@[Returns Days]]),"")' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Customer Settlement Date' '=[@[Shipment Date]]+N(XLOOKUP([@[Customer ID]],Entities[EntityID],Entities[PaymentDays],0))+_DebtorDelay' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Customer Settlement Mnth' ('=' + ($mn -f '[@[Customer Settlement Date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'Purchase Inv date' '=[@[Delivery date]]' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Purchase Invoice Mnth' ('=' + ($mn -f '[@[Purchase Inv date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'Purchase Settlement Date' '=[@[Purchase Inv date]]+XLOOKUP([@[Product ID]],Products[ProductID],Products[PayTerms],0)+_CreditorDelay' 'dd/mm/yyyy' | Out-Null
    Add-FormulaColumn $loOr 'Purchase Settlement Mnth' ('=' + ($mn -f '[@[Purchase Settlement Date]]')) '0' | Out-Null
    Add-FormulaColumn $loOr 'FXRate2GBP' '=XLOOKUP([@Currency],AppliedFx[Curr],AppliedFx[RatetoGBP],1)' '0.0000' | Out-Null

    # Lists sheet: one spilled list per name used by data validation (built after the columns it reads exist)
    $wsL = $wb.Worksheets.Add([Type]::Missing, $wsO); $wsL.Name = 'Lists'
    $wsL.Cells.Item(2, 2).Value2 = 'Lists used by data validation and the entry forms (calculated - do not type here)'; $wsL.Cells.Item(2, 2).Font.Bold = $true
    $col = 2
    foreach ($kv in $lists.GetEnumerator()) {
        $letter = if ($col -le 26) { [string][char](64 + $col) } else { 'A' + [char](64 + $col - 26) }
        $head = $wsL.Range("${letter}4"); $cell = $wsL.Range("${letter}5")
        $head.Value2 = [string]$kv.Key; $head.Font.Bold = $true
        $cell.Formula2 = [string]$kv.Value
        Set-Name $kv.Key ("=Lists!`$$letter`$5")
        $col++
    }

    # ============================================================ 14. formats and validation
    Set-Format $loPr 'Margin' '0.0%'
    foreach ($cn in 'Order Date','OR Del Date') { Set-Format $loOr $cn 'dd/mm/yyyy' }
    foreach ($cn in 'Discount','Returns Pct') { Set-Format $loOr $cn '0.0%' }
    Set-Format $loOr 'OR Sell Price' '£#,##0.00'
    foreach ($cn in 'CostQ1','CostQ2','CostQ3') { Set-Format $loSrc $cn '#,##0.0000' }

    Set-ListValidation $loEnt 'Relationship' '=_Relationships#'
    Set-ListValidation $loEnt 'TypeID' '=_EntityTypeIDs#'
    Set-ListValidation $loEnt 'Status' '=_Status#'
    Set-ListValidation $loET 'Relationship' '=_Relationships#'
    Set-ListValidation $loCT 'TermTypeID' '=_TermTypeIDs#'
    Set-ListValidation $loCT 'AppliesTo' '=_AppliesTo#'
    Set-ListValidation $loTP 'TermID' '=_TermIDs#'
    Set-ListValidation $loTP 'Unit' '=_ParamUnits#'
    Set-ListValidation $loEC 'EntityID' '=_EntityIDs#'
    Set-ListValidation $loEC 'TermID' '=_TermIDs#'
    Set-ListValidation $loEl 'Type' '=_ElementTypes#'
    Set-ListValidation $loSrc 'ElementID' '=_ElementIDs#'
    Set-ListValidation $loSrc 'SupplierID' '=_SupplierIDs#'
    Set-ListValidation $loSrc 'Currency' '=_Currencies#'
    Set-ListValidation $loSrc 'Status' '=_TxStatus#'
    Set-ListValidation $loPE 'ProductID' '=_ProductIDs#'
    Set-ListValidation $loPE 'ElementID' '=_ElementIDs#'
    Set-ListValidation $loPr 'Status' '=_TxStatus#'
    Set-ListValidation $loOr 'Type' '=_TxType#'
    Set-ListValidation $loOr 'Status' '=_RevStatus#'
    Set-ListValidation $loOr 'Order Freq' '=_OrderTypes#'
    Set-ListValidation $loOr 'Customer ID' '=_CustomerIDs#'
    Set-ListValidation $loOr 'Product ID' '=_ProductIDs#'
    Set-ListValidation $loOr 'Currency' '=_Currencies#'
    Set-ListValidation $loOr 'Unit Fee Basis' '=_FeeBasis#'
    Set-ListValidation $loOr 'Licence Basis' '=_FeeBasis#'
    Set-ListValidation $loOr 'Entry Status' '=_TxStatus#'
    foreach ($cn in 'SP Override','Del Override','Returns Enabled') { Set-ListValidation $loOr $cn 'TRUE,FALSE' }

    Mark-Inputs $loEnt @('EntityID','Name','Relationship','TypeID','Status')
    Mark-Inputs $loCT @('TermID','TermTypeID','AppliesTo','Name','Description')
    Mark-Inputs $loTP @('TermParamID','TermID','ParameterName','ParameterValue','Unit')
    Mark-Inputs $loEC @('ContractTermID','EntityID','TermID')
    Mark-Inputs $loPr @('ProductID','Name','Description','Margin','OpeningStock','Status')
    Mark-Inputs $loPE @('ProductElementID','ProductID','ElementID','QtyPerProduct')
    Mark-Inputs $loEl @('ElementID','Type','Name','Description','Status')
    Mark-Inputs $loSrc @('SourceID','ElementID','SupplierID','LeadTime','Currency','Q1','CostQ1','Q2','CostQ2','Q3','CostQ3','Status')
    Mark-Inputs $loOr $orderInputs

    foreach ($ws in $wsE, $wsT, $wsP, $wsO) { foreach ($lo in @($ws.ListObjects)) { $lo.Range.Columns.AutoFit() | Out-Null } }
    $wsL.Range('B4:AB4').Columns.AutoFit() | Out-Null

    # Re-enter dashboard formulas so they bind to the workbook-level names
    foreach ($a in 'D5','D8') { $dash.Range($a).Formula2 = $dash.Range($a).Formula2 }

    # ============================================================ 15. recalculate and check for errors in the entry tables
    # Only the entry sheets: the Sales/COGS/OOC sheets use the VBA function LGetCost, which can't run with macros off
    foreach ($ws in $dash, $wsE, $wsT, $wsP, $wsO, $wsL) { $ws.Calculate() }
    foreach ($ws in $dash, $wsE, $wsT, $wsP, $wsO, $wsL) { $ws.Calculate() }
    foreach ($tn in 'Entities','EntityTypes','CommercialTerms','TermParameters','EntityContracts','Products','ProductElements','Elements','ElementSources','Orders') {
        $lo = Find-XlTable $wb $tn
        $v = $lo.DataBodyRange.Value2; $errs = 0
        foreach ($x in $v) { if ($x -is [int] -and $x -lt -2146820000) { $errs++ } }
        Log ("Check {0}: {1} rows, {2} error cells" -f $tn, $lo.ListRows.Count, $errs)
    }
}

$log | Out-File $logPath -Encoding utf8

# Step 2 (28/11/2026): accounts, overheads, payroll and funding - see docs/reporting-proposal.md
& "$PSScriptRoot\upgrade-v11-inputs.ps1" -Path $dst
Write-Host "Log written to $logPath"
