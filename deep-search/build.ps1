# Builds build\DeepSearch.accda from src\*.bas. Access runs hidden; nothing else needs to be open.
# Usage: powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out = Join-Path $root 'build\DeepSearch.accda'
$tmp = Join-Path $env:TEMP ('ds-build-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Force (Split-Path $out), $tmp | Out-Null
$work = Join-Path $tmp 'DeepSearch.accda'

# LoadFromText wants ANSI text with CRLF line ends
foreach ($m in 'dsEngine', 'dsReplace', 'dsUI', 'dsBuild') {
    $text = [IO.File]::ReadAllText((Join-Path $root "src\$m.bas")) -replace "`r?`n", "`r`n"
    if ($text -match '[^\x00-\x7F]') { throw "$m.bas contains non-ASCII characters" }
    [IO.File]::WriteAllText((Join-Path $tmp "$m.bas"), $text, [Text.Encoding]::ASCII)
}

$a = New-Object -ComObject Access.Application
try {
    $a.Visible = $false
    $a.NewCurrentDatabase($work, 12)
    foreach ($m in 'dsEngine', 'dsReplace', 'dsUI', 'dsBuild') { $a.LoadFromText(5, $m, (Join-Path $tmp "$m.bas")); "loaded $m" }
    $r = $a.Run('dsBuildAll'); "dsBuildAll: $r"
    if ($r -ne 'OK') { throw "build failed: $r" }
    $a.DoCmd.DeleteObject(5, 'dsBuild')
    $a.RunCommand(126)
    "IsCompiled=" + $a.IsCompiled
    if (-not $a.IsCompiled) { throw 'the add-in does not compile' }
    $db = $a.CurrentDb()
    "objects: " + (($a.CurrentProject.AllForms | ForEach-Object Name) + ($a.CurrentProject.AllModules | ForEach-Object Name) -join ', ')
    "tables: " + (($db.TableDefs | Where-Object { $_.Name -notlike 'MSys*' } | ForEach-Object Name) -join ', ')
    "references: " + (($a.References | ForEach-Object { $_.Name + $(if ($_.IsBroken) { ' (BROKEN)' }) }) -join ', ')
} finally {
    if ($db) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($db) }
    try { $a.CloseCurrentDatabase() } catch {}
    $a.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a)
}
$db = $null; $a = $null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
# compact into the final file (Access needs a moment to let go of it)
$dao = New-Object -ComObject DAO.DBEngine.120
if (Test-Path $out) { Remove-Item $out -Force }
for ($i = 0; $i -lt 20; $i++) {
    try { $dao.CompactDatabase($work, $out); break } catch { if ($i -eq 19) { throw }; Start-Sleep -Milliseconds 700 }
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($dao)
Remove-Item $tmp -Recurse -Force
"built $out ({0:N0} KB)" -f ((Get-Item $out).Length / 1KB)
