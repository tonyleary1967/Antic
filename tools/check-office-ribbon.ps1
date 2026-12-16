# Read-only: shows Excel's saved ribbon entries for add-ins (AppCommands) and which control IDs each one uses.
$dir = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef\AppCommands\18.0'
Get-ChildItem $dir -Recurse -Force -File | ForEach-Object {
    $t = Get-Content $_.FullName -Raw
    $ids = [regex]::Matches($t, '(Tacheter|AnticTest)\.(Group|Open|Taskpane)') | ForEach-Object Value | Sort-Object -Unique
    '{0:dd/MM HH:mm:ss} {1,6} {2}  ids: {3}' -f $_.LastWriteTime, $_.Length, $_.FullName.Substring($dir.Length), ($ids -join ', ')
}
