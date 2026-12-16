# Clears Office's add-in cache (%LOCALAPPDATA%\Microsoft\Office\16.0\Wef), Microsoft's standard fix when an add-in
# drops off the ribbon or keeps an old icon or manifest. Office rebuilds the cache when it next opens; add-ins from the
# shared-folder catalog then need adding again (Home > Add-ins > More Add-ins > Shared Folder).
# Run it in your own Terminal (not from the Claude app, whose copy of AppData may be separate), with every Office app closed.
$office = Get-Process EXCEL, WINWORD, POWERPNT, OUTLOOK, MSACCESS, ONENOTE -ErrorAction SilentlyContinue
if ($office) { Write-Host "Close these first: $(($office.ProcessName | Sort-Object -Unique) -join ', ')" -ForegroundColor Yellow; return }
$wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
if (-not (Test-Path $wef)) { Write-Host "Nothing to clear: $wef does not exist."; return }
Get-ChildItem $wef -Force | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
$left = @(Get-ChildItem $wef -Force -ErrorAction SilentlyContinue).Count
if ($left) { Write-Host "Cleared most of the cache; $left item(s) were in use and stayed." -ForegroundColor Yellow }
else { Write-Host "Office add-in cache cleared. Open Excel and add Antic from Home > Add-ins > More Add-ins > Shared Folder." -ForegroundColor Green }
