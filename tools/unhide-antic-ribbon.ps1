# Puts the Antic group back on Excel's Home tab when Excel's ribbon customisation (Excel.officeUI) has hidden it.
# It removes only the entries that name the Antic add-ins (live 80e166db…, test 99b3b095…): the hidden Antic groups and
# the Antic (test) Quick Access Toolbar button. Every other customisation is kept. A dated backup copy is saved first.
# Run in your own Terminal with Excel closed (Excel rewrites the file when it closes).
if (Get-Process EXCEL -ErrorAction SilentlyContinue) { Write-Host 'Close Excel first.' -ForegroundColor Yellow; return }
$file = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\Excel.officeUI'
if (-not (Test-Path $file)) { Write-Host "No ribbon customisation file at $file, so nothing is hiding Antic."; return }
$backup = "$file.backup-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
Copy-Item $file $backup
$text = [IO.File]::ReadAllText($file)
$pattern = '<mso:(group|control)\s[^>]*idQ="x\d+:[^"]*(80e166db-71b4-4215-bcfb-c1dae6ab2b50|99b3b095-7c1d-49fc-aef4-a172fc63ed67)[^"]*"[^>]*/>'
$before = ([regex]::Matches($text, 'idQ="x\d+:')).Count
$text = [regex]::Replace($text, $pattern, '')
$found = $before - ([regex]::Matches($text, 'idQ="x\d+:')).Count
$text = $text.Replace('<mso:tab idQ="mso:TabHome"></mso:tab>', '').Replace('<mso:tabs></mso:tabs>', '')
[IO.File]::WriteAllText($file, $text, (New-Object Text.UTF8Encoding $false))
Write-Host "Removed $found Antic entr$(if ($found -eq 1) {'y'} else {'ies'}) from the ribbon customisation. Backup: $backup" -ForegroundColor Green
Write-Host 'Open Excel: Antic should be at the right-hand end of the Home tab.'
