# Read-only: lists Office add-in cache files changed in the last hour and shows the small ones that mention Antic.
$wef = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
$since = (Get-Date).AddHours(-1)
Get-ChildItem $wef -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt $since } |
    ForEach-Object { '{0:HH:mm:ss} {1,8} {2}' -f $_.LastWriteTime, $_.Length, $_.FullName.Substring($wef.Length) }
Write-Host '== Files mentioning the live add-in ID'
Get-ChildItem $wef -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -lt 200KB } |
    Where-Object { (Get-Content $_.FullName -Raw -ErrorAction SilentlyContinue) -match '80e166db' } | ForEach-Object {
        Write-Host "-- $($_.FullName.Substring($wef.Length))"
        $t = Get-Content $_.FullName -Raw
        if ($t.Length -gt 1500) { $t = $t.Substring(0, 1500) + ' ...' }
        $t
    }
