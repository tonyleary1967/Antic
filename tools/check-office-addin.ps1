# Read-only check of why an Antic add-in might not show in Excel. Changes nothing.
# Run it in your own Terminal: & .\tools\check-office-addin.ps1
$ids = @{ '80e166db-71b4-4215-bcfb-c1dae6ab2b50' = 'Antic (live)'; '99b3b095-7c1d-49fc-aef4-a172fc63ed67' = 'Antic (test)' }
$wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
Write-Host "== Office add-in cache: $wef"
if (Test-Path $wef) {
    Get-ChildItem $wef -Force | ForEach-Object { '   {0,-42} {1:dd/MM/yyyy HH:mm}' -f $_.Name, $_.LastWriteTime }
    foreach ($id in $ids.Keys) {
        $hits = @(Get-ChildItem $wef -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -lt 2MB } | Select-String -Pattern $id -SimpleMatch -List -ErrorAction SilentlyContinue)
        '   {0}: mentioned in {1} cached file(s)' -f $ids[$id], $hits.Count
        $hits | Select-Object -First 3 | ForEach-Object { '      ' + $_.Path.Substring($wef.Length) }
    }
} else { '   (none)' }
Write-Host "== Trusted catalogs"
Get-ChildItem 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs' -ErrorAction SilentlyContinue | ForEach-Object { $p = Get-ItemProperty $_.PSPath; '   {0}  Flags={1}  ShowInMenu={2}' -f $p.Url, $p.Flags, $p.ShowInMenu }
foreach ($m in 'manifest.xml', 'manifest-test.xml') {
    $f = "\\LAPTOP-IUNGG938\TacheterCatalog\$m"
    if (Test-Path $f) { [xml]$x = Get-Content $f -Raw; '   {0}: reachable, Version {1}, {2}' -f $m, $x.OfficeApp.Version, $x.OfficeApp.DisplayName.DefaultValue } else { "   $m NOT reachable at $f" }
}
Write-Host "== Office registry under WEF"
Get-ChildItem 'HKCU:\Software\Microsoft\Office\16.0\WEF' -ErrorAction SilentlyContinue | ForEach-Object { '   ' + $_.PSChildName }
Write-Host "== Excel disabled items / policies"
$d = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems'
if (Test-Path $d) { (Get-Item $d).Property | ForEach-Object { "   disabled item: $_" } } else { '   none' }
foreach ($p in 'HKCU:\Software\Policies\Microsoft\Office\16.0\WEF', 'HKLM:\Software\Policies\Microsoft\Office\16.0\WEF') {
    if (Test-Path $p) { "   policy at ${p}:"; Get-ItemProperty $p | Out-String | Write-Host }
}
Write-Host "== Excel running: $([bool](Get-Process EXCEL -ErrorAction SilentlyContinue))"
