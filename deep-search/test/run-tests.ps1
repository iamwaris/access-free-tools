# Quality checks for Deep Search. Access runs hidden. Works on copies only (test\work).
# Usage: powershell -ExecutionPolicy Bypass -File test\run-tests.ps1 [-Shots <folder>] [-SkipInventory]
param([string]$Shots = "", [switch]$SkipInventory)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$work = Join-Path $PSScriptRoot 'work'
$token = 'ZQ' + 'TOKEN'
$script:pass = 0; $script:fail = 0

function Check([string]$name, [bool]$ok, [string]$extra = '') {
    if ($ok) { $script:pass++; "PASS $name" } else { $script:fail++; "FAIL $name" + $(if ($extra) { "`n     $extra" }) }
}
function Run([string]$proc, [object[]]$params = @()) {
    # values that came out of a cmdlet are wrapped in PSObject, which COM cannot marshal: unwrap them
    $all = [object[]](@("$script:lib.$proc") + @($params | ForEach-Object { if ($null -ne $_) { $_.PSObject.BaseObject } else { $_ } }))
    return $script:a.GetType().InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $script:a, $all)
}
function Search([string]$term, [int]$lookIn = 63, [bool]$case = $false, [bool]$whole = $false) {
    $n = Run 'dsRunSearch' @($term, $lookIn, $case, $whole)
    $rows = @()
    foreach ($line in ((Run 'dsResultsDump') -split "`n")) {
        if (-not $line) { continue }
        $p = $line -split "`t"
        $rows += [pscustomobject]@{ Group = $p[0]; Obj = $p[1]; Where = $p[2]; Line = [int]$p[3]; Text = $p[4]; Target = $p[5]; Status = $p[6]; Key = "$($p[0])|$($p[1])|$($p[2])" }
    }
    return [pscustomobject]@{ Count = $n; Rows = $rows }
}
function SetDiff($expected, $actual) {
    $missing = @($expected | Where-Object { $actual -notcontains $_ })
    $extra = @($actual | Where-Object { $expected -notcontains $_ })
    if ($missing.Count -or $extra.Count) { return "missing: [" + ($missing -join '; ') + "] unexpected: [" + ($extra -join '; ') + "]" }
    return ''
}
function Snapshot {
    $items = @()
    $db = $script:a.CurrentDb()
    foreach ($t in $db.TableDefs) { if ($t.Name -notlike 'MSys*') { $items += "T|$($t.Name)|$($t.LastUpdated)" } }
    foreach ($q in $db.QueryDefs) { $items += "Q|$($q.Name)|$($q.LastUpdated)|$($q.SQL.Length)" }
    foreach ($col in 'AllForms', 'AllReports', 'AllMacros', 'AllModules') {
        foreach ($o in $script:a.CurrentProject.$col) { $items += "$col|$($o.Name)|$($o.DateModified)" }
    }
    return ($items | Sort-Object) -join "`n"
}
function CodeScan([string]$term, [bool]$case = $false) {
    # independent implementation: read every module through the VBE and look for the term line by line
    $keys = @()
    $cmp = if ($case) { [StringComparison]::Ordinal } else { [StringComparison]::OrdinalIgnoreCase }
    foreach ($proj in $script:a.VBE.VBProjects) {
        $file = ''; try { $file = $proj.FileName } catch {}
        if ($file -ne $script:a.CurrentProject.FullName) { continue }
        foreach ($comp in $proj.VBComponents) {
            $cm = $comp.CodeModule
            for ($i = 1; $i -le $cm.CountOfLines; $i++) {
                if ($cm.Lines($i, 1).IndexOf($term, $cmp) -ge 0) { $keys += "Code|$($comp.Name)|$i" }
            }
        }
    }
    return $keys
}

Add-Type @'
using System; using System.Drawing; using System.Runtime.InteropServices;
public class DsShot {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
  [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint f);
  [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
  // Shows the window off-screen without activating it, captures it with PrintWindow, hides it again.
  public static void Capture(IntPtr h, string file, int w, int ht) {
    SetProcessDPIAware();
    SetWindowPos(h, IntPtr.Zero, -6000, 0, w, ht, 0x0010 | 0x0004);
    ShowWindow(h, 4);
    System.Threading.Thread.Sleep(1500);
    RECT r; GetWindowRect(h, out r);
    using (var bmp = new Bitmap(r.R - r.L, r.B - r.T)) {
      using (var g = Graphics.FromImage(bmp)) { IntPtr dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); }
      bmp.Save(file, System.Drawing.Imaging.ImageFormat.Png);
    }
    ShowWindow(h, 0);
  }
}
'@ -ReferencedAssemblies System.Drawing

# ---------------------------------------------------------------- prepare
if (Test-Path $work) { Remove-Item $work -Recurse -Force }
New-Item -ItemType Directory -Force $work | Out-Null
Copy-Item (Join-Path $root 'build\DeepSearch.accda') $work
$script:lib = Join-Path $work 'DeepSearch'
$fixture = Join-Path $work 'fixture.accdb'
$fixMod = Join-Path $work 'zzFix.bas'
[IO.File]::WriteAllText($fixMod, ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'fixture.bas')) -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII)
$macroFile = Join-Path $work 'mcrFix.txt'
$macroText = "Version =196611`r`nColumnsShown =0`r`nBegin`r`n    Action =`"MsgBox`"`r`n    Argument =`"$token message`"`r`n    Argument =`"-1`"`r`n    Argument =`"0`"`r`n    Argument =`"Fixture`"`r`nEnd`r`n"
[IO.File]::WriteAllText($macroFile, $macroText, [Text.Encoding]::Unicode)

$script:a = New-Object -ComObject Access.Application
$a = $script:a
try {
    $a.Visible = $false
    $a.AutomationSecurity = 1

    # ---------------------------------------------------------------- build checks
    $a.OpenCurrentDatabase((Join-Path $work 'DeepSearch.accda'))
    Check 'build: compiled' $a.IsCompiled
    $mods = @($a.CurrentProject.AllModules | ForEach-Object Name)
    Check 'build: only dsEngine, dsReplace and dsUI ship' (($mods | Sort-Object) -join ',' -eq 'dsEngine,dsReplace,dsUI') ($mods -join ',')
    # hold the Database object: a recordset opened on a temporary CurrentDb() can lose its parent and read empty
    $bdb = $a.CurrentDb()
    $reg = $bdb.OpenRecordset('SELECT Count(*) FROM USysRegInfo').Fields(0).Value
    Check 'build: USysRegInfo has 3 rows' ($reg -eq 3) "$reg"
    $left = $bdb.OpenRecordset('SELECT Count(*) FROM dsResult').Fields(0).Value
    Check 'build: result table ships empty' ($left -eq 0) "$left"
    $broken = @($a.References | Where-Object { $_.IsBroken })
    Check 'build: no broken references' ($broken.Count -eq 0)
    $declares = 0
    foreach ($c in $a.VBE.ActiveVBProject.VBComponents) { $cm = $c.CodeModule; if ($cm.CountOfLines -gt 0 -and $cm.Lines(1, $cm.CountOfLines) -match '(?im)^\s*(Public |Private )?Declare ') { $declares++ } }
    Check 'build: no API Declare statements (same file for 32-bit and 64-bit)' ($declares -eq 0)
    $a.CloseCurrentDatabase()

    # ---------------------------------------------------------------- fixture
    $a.NewCurrentDatabase($fixture, 12)
    $a.LoadFromText(5, 'zzFix', $fixMod)
    $r = $a.Eval('zzBuildFixture("' + $macroFile + '")')
    if ($r -ne 'OK') { throw "fixture: $r" }
    $a.DoCmd.DeleteObject(5, 'zzFix')
    $a.RunCommand(126)
    $a.CloseCurrentDatabase()
    Start-Sleep -Milliseconds 500
    $clean = Join-Path $work 'fixture-clean.accdb'
    Copy-Item $fixture $clean
    $a.OpenCurrentDatabase($fixture)
    [void](Run 'dsSetQuiet' @($true))
    [void](Run 'dsClearCache')

    $before = Snapshot

    # ---------------------------------------------------------------- 1. exact result set
    $expected = @(
        "Table|tbl$token|Table name",
        "Table|tblPlain|Table description",
        "Table|tblPlain|Field name",
        "Table|tblPlain|Field 'Txt', Caption",
        "Table|tblPlain|Field 'Txt', Description",
        "Table|tblPlain|Field 'Txt', Default Value",
        "Table|tblPlain|Field 'Txt', Validation Rule",
        "Table|tblPlain|Field 'Txt', Validation Text",
        "Table|tblPlain|Field 'RefID', Row Source",
        "Table|tblPlain|Relationship with tbl$token",
        "Query|qry$token|Query name",
        "Query|qry$token|SQL, line 1",
        "Query|qryPlain|Query description",
        "Query|qryPlain|SQL, line 3",
        "Form|frmFix|Form, Caption",
        "Form|frmFix|Form, Record Source",
        "Form|frmFix|Text box 'txtA', Control Source",
        "Form|frmFix|Label 'lblZ', Caption",
        "Form|frmFix|Button 'cmd$token', Name",
        "Form|frmFix|Combo box 'cboA', Row Source",
        "Form|frmFix|Text box 'txtB', Tag",
        "Form|frmFix|Text box 'txtC', Tag",
        "Form|frm$token|Form name",
        "Report|rptFix|Report, Caption",
        "Report|rptFix|Text box 'txtR', Control Source",
        "Macro|mcrFix|Action 1 (MsgBox), Argument"
    )
    $s = Search $token
    $design = @($s.Rows | Where-Object { $_.Group -ne 'Code' } | ForEach-Object Key)
    $d = SetDiff $expected $design
    Check '1. every planted place is found, nothing else (tables, queries, forms, report, macro)' (-not $d) $d
    $codeExpected = CodeScan $token
    $codeActual = @($s.Rows | Where-Object { $_.Group -eq 'Code' } | ForEach-Object { "Code|$($_.Obj)|$($_.Line)" })
    $d = SetDiff $codeExpected $codeActual
    Check "1. code results equal an independent line-by-line scan ($($codeExpected.Count) lines)" ((-not $d) -and $codeExpected.Count -ge 5) $d
    Check '1. returned count equals the number of rows' ($s.Count -eq $s.Rows.Count) "$($s.Count) vs $($s.Rows.Count)"
    Check '1. table data is not searched' (-not ($s.Rows | Where-Object { $_.Obj -eq 'tblOther' }))
    $long = $s.Rows | Where-Object { $_.Where -eq "Combo box 'cboA', Row Source" }
    Check '1. long property split over several lines: snippet shows the match' ($long -and $long.Text.Contains($token) -and $long.Text.StartsWith('...')) "$($long.Text)"
    $err = Run 'dsGetLastError'
    Check '1. no unreadable objects reported' (-not $err) $err

    # ---------------------------------------------------------------- 2. options
    $s = Search $token 63 $true $false
    $exp = @($expected | Where-Object { $_ -ne "Form|frmFix|Text box 'txtB', Tag" })
    $d = SetDiff $exp @($s.Rows | Where-Object { $_.Group -ne 'Code' } | ForEach-Object Key)
    Check '2. match case leaves out the lower-case decoy only' (-not $d) $d
    $d = SetDiff (CodeScan $token $true) @($s.Rows | Where-Object { $_.Group -eq 'Code' } | ForEach-Object { "Code|$($_.Obj)|$($_.Line)" })
    Check '2. match case in code equals the independent scan' (-not $d) $d

    $s = Search $token 63 $false $true
    $notWhole = @("Table|tbl$token|Table name", "Table|tblPlain|Field name", "Table|tblPlain|Field 'RefID', Row Source", "Table|tblPlain|Relationship with tbl$token",
        "Query|qry$token|Query name", "Form|frmFix|Button 'cmd$token', Name", "Form|frmFix|Text box 'txtC', Tag", "Form|frm$token|Form name")
    $exp = @($expected | Where-Object { $notWhole -notcontains $_ })
    $d = SetDiff $exp @($s.Rows | Where-Object { $_.Group -ne 'Code' } | ForEach-Object Key)
    Check '2. whole word leaves out names that only contain the word' (-not $d) $d
    $wholeCode = @($s.Rows | Where-Object { $_.Group -eq 'Code' })
    Check '2. whole word in code: no line where the word is only part of a longer name' (($wholeCode.Count -ge 2) -and -not ($wholeCode | Where-Object { $_.Text -notmatch "(?<![A-Za-z0-9_])$token(?![A-Za-z0-9_])" })) ($wholeCode.Text -join ' / ')

    $groups = @{ 1 = 'Table'; 2 = 'Query'; 4 = 'Form'; 8 = 'Report'; 16 = 'Macro'; 32 = 'Code' }
    $bad = @()
    foreach ($flag in $groups.Keys) {
        $s = Search $token $flag
        $want = if ($flag -eq 32) { $codeExpected.Count } else { @($expected | Where-Object { $_.StartsWith($groups[$flag] + '|') }).Count }
        if ($s.Count -ne $want -or ($s.Rows | Where-Object { $_.Group -ne $groups[$flag] })) { $bad += "$($groups[$flag]): $($s.Count) vs $want" }
    }
    Check '2. each look-in group on its own returns only that group' ($bad.Count -eq 0) ($bad -join '; ')

    Check '2. empty term returns -1 and no rows' ((Search '').Count -eq -1)
    Check '2. a word that is not there returns 0' ((Search 'NoSuchWordAnywhere9731').Count -eq 0)
    $s = Search "'$token'"
    Check "2. search text with quotes ('$token')" ($s.Count -ge 3 -and ($s.Rows | Where-Object { $_.Key -eq 'Query|qryPlain|SQL, line 3' })) "$($s.Count)"
    $s = Search '& [Txt]'
    Check '2. search text with brackets and ampersand' (($s.Rows | ForEach-Object Key) -contains "Form|frmFix|Text box 'txtA', Control Source") (($s.Rows | ForEach-Object Key) -join '; ')
    $s = Search ('="' + $token + '" & [Txt]')
    $hit = $s.Rows | Where-Object { $_.Key -eq "Form|frmFix|Text box 'txtA', Control Source" }
    Check '2. quotes inside a form property are read as typed, not as escaped text' ($hit -and $hit.Text -eq ('="' + $token + '" & [Txt]')) "$($hit.Text)"
    $s = Search '<>"'
    Check '2. search text with angle brackets and a quote' (($s.Rows | ForEach-Object Key) -contains "Table|tblPlain|Field 'Txt', Validation Rule") (($s.Rows | ForEach-Object Key) -join '; ')

    # ---------------------------------------------------------------- 3. read-only proof
    $after = Snapshot
    Check '3. the searched database is unchanged (objects and modified dates identical)' ($before -eq $after)

    # ---------------------------------------------------------------- 4. cache picks up changes
    [void](Search $token)
    $a.CurrentDb().QueryDefs.Item('qryClean').SQL = "SELECT ID, 'NEWTOK77' AS X FROM tblOther;"
    Start-Sleep -Seconds 3
    $a.DoCmd.OpenForm('frmClean', 1)          # design view
    $a.Forms.Item('frmClean').Caption = 'Changed NEWTOK77'
    $a.DoCmd.Close(2, 'frmClean', 1)          # save
    $s = Search 'NEWTOK77'
    $keys = @($s.Rows | ForEach-Object Key)
    Check '4. a changed query is found on the next search' ($keys -contains 'Query|qryClean|SQL, line 1') ($keys -join '; ')
    Check '4. a changed form is re-read, not served from the cache' ($keys -contains 'Form|frmClean|Form, Caption') ($keys -join '; ')

    # ---------------------------------------------------------------- 5. open at the match
    $opens = @(
        @('Table', 'tblPlain', '', 0, 0), @('Query', 'qryPlain', '', 0, 1), @('Form', 'frmFix', 'txtA', 0, 2),
        @('Report', 'rptFix', 'txtR', 0, 3), @('Macro', 'mcrFix', '', 0, 4)
    )
    foreach ($o in $opens) {
        $ok = Run 'dsOpenResult' @($o[0], $o[1], $o[2], $o[3])
        $state = $a.SysCmd(10, $o[4], $o[1])
        $detail = ''
        $sel = $true
        if ($ok -and $o[0] -eq 'Form') { $sel = $a.Forms.Item($o[1]).CurrentView -eq 0 -and $a.Forms.Item($o[1]).Controls.Item($o[2]).InSelection }
        if (-not $ok) { $detail = Run 'dsGetLastError' }
        if ($o[0] -eq 'Macro') { Check '5. open Macro: opened, or selected in the Navigation Pane when design view is unavailable' $ok "ok=$ok $detail" }
        else { Check "5. open $($o[0]) in design view" ($ok -and $state -ne 0 -and $sel) "ok=$ok state=$state $detail" }
        try { $a.DoCmd.Close($o[4], $o[1], 2) } catch {}
    }
    $codeRow = (Search $token 32).Rows | Where-Object { $_.Obj -eq 'modFix' } | Select-Object -First 1
    $ok = Run 'dsOpenResult' @('Code', 'modFix', '', $codeRow.Line)
    $pane = $a.VBE.ActiveCodePane
    Check '5. open code: the right module is in front' ($ok -and $pane.CodeModule.Parent.Name -eq 'modFix') "ok=$ok"
    try { $a.VBE.MainWindow.Visible = $false } catch {}
    Check '5. opening a missing object reports failure instead of crashing' (-not (Run 'dsOpenResult' @('Form', 'frmDoesNotExist', '', 0)))

    # ---------------------------------------------------------------- 6. the screen
    # A form with its own code module does not expose its members to PowerShell, so the screen is read through Eval.
    function Ui([string]$expr) { return $script:a.Eval("Forms!dsSearch!$expr") }
    [void](Run 'dsStart')
    Check '6. search form opens with a hint (Form_Load ran)' ((Ui 'lblStatus.Caption') -like 'Type a word*') (Ui 'lblStatus.Caption')
    if ($Shots) { New-Item -ItemType Directory -Force $Shots | Out-Null; [DsShot]::Capture([IntPtr]$a.hWndAccessApp(), (Join-Path $Shots 'ds-1-empty.png'), 1500, 1000) }
    $total = (Search $token).Count
    $shown = Run 'dsSearchFor' @($token)
    Check '6. the list shows every match' ($shown -eq $total) "$shown vs $total"
    $status = Ui 'lblStatus.Caption'
    Check '6. status line in plain words' ($status -like "$total matches for `"$token`" in * objects.*") $status
    $chips = "$(Ui 'cmdChipAll.Caption') | $(Ui 'cmdChipForm.Caption') | $(Ui 'cmdChipQuery.Caption') | $(Ui 'cmdChipMacro.Caption')"
    Check '6. chips show counts' ($chips -eq "All  $total | Forms  9 | Queries  4 | Macros  1") $chips
    if ($Shots) { [DsShot]::Capture([IntPtr]$a.hWndAccessApp(), (Join-Path $Shots 'ds-2-results.png'), 1500, 1000) }
    [void](Run 'dsFilter' @('Form'))
    Check '6. chip filter narrows the list to that group' ((Run 'dsVisibleCount') -eq 9 -and (Ui 'cmdChipForm.FontBold') -and -not (Ui 'cmdChipAll.FontBold')) "visible=$(Run 'dsVisibleCount')"
    if ($Shots) { [DsShot]::Capture([IntPtr]$a.hWndAccessApp(), (Join-Path $Shots 'ds-3-filtered.png'), 1500, 1000) }
    [void](Run 'dsOpenCurrent')
    Check '6. Open on the selected row opens that form in design view' ($a.SysCmd(10, 2, 'frmFix') -ne 0 -and $a.Forms.Item('frmFix').CurrentView -eq 0)
    try { $a.DoCmd.Close(2, 'frmFix', 2) } catch {}
    [void](Run 'dsFilter' @('All'))
    Check '6. the All chip shows everything again' ((Run 'dsVisibleCount') -eq $total)
    $csv = Join-Path $work 'results.csv'
    $okCsv = Run 'dsExportCsv' @($csv)
    $csvLines = if (Test-Path $csv) { @(Get-Content $csv -Encoding UTF8) } else { @() }
    Check '6. CSV export has a header and one line per match' ($okCsv -and $csvLines.Count -eq $total + 1 -and $csvLines[0] -like '*Type,Object,Where,Line,Text') "$($csvLines.Count) lines"
    [void](Run 'dsSearchFor' @(''))
    Check '6. empty box gives a plain message, not an error' ((Ui 'lblStatus.Caption') -eq 'Type something to search for first.') (Ui 'lblStatus.Caption')
    $none = Run 'dsSearchFor' @('NoSuchWordAnywhere9731')
    Check '6. no match: empty list and a helpful message' ($none -eq 0 -and (Ui 'lblStatus.Caption') -like 'Nothing found for*') (Ui 'lblStatus.Caption')
    $help = Run 'dsHelp'
    Check '6. help text available' ($help -like '*never changes anything*' -and $help -like '*backup copy*')
    [void](Run 'dsFilter' @('Macro'))
    Check '6. ticking a row that cannot be replaced is refused with an explanation' ((Run 'dsTickGuard') -eq $true -and (Ui 'lblStatus.Caption') -like 'This one has to be changed by hand*') (Ui 'lblStatus.Caption')
    $a.DoCmd.Close(2, 'dsSearch', 2)
    $a.CloseCurrentDatabase()

    # ---------------------------------------------------------------- 8. replace
    function OpenCopy([string]$name) {
        $p = Join-Path $work $name
        Copy-Item $clean $p
        $script:a.OpenCurrentDatabase($p)
        [void](Run 'dsSetQuiet' @($true)); [void](Run 'dsClearCache')
        return $p
    }
    $new = 'NEWNAME1'
    $p1 = OpenCopy 'rep1.accdb'
    $s = Search $token
    $canReplace = @($s.Rows | Where-Object { $_.Target }).Count
    $manual = @($s.Rows | Where-Object { -not $_.Target } | ForEach-Object Key)
    $d = SetDiff @("Table|tblPlain|Relationship with tbl$token", 'Macro|mcrFix|Action 1 (MsgBox), Argument') $manual
    Check '8. only the relationship and the macro action are marked as change-by-hand' (-not $d) $d
    $why = Run 'dsRunReplace' @($new)
    $counts = Run 'dsGetReplaceCounts'
    Check "8. replace everything: $canReplace rows changed, none skipped" ($why -eq '' -and $counts -eq "$canReplace/0") "why=[$why] counts=$counts $(Run 'dsGetLastError')"
    $bk = Run 'dsGetBackupPath'
    $bkOk = $false
    if ($bk -and (Test-Path $bk)) {
        $dao = New-Object -ComObject DAO.DBEngine.120
        $bdb = $dao.OpenDatabase($bk, $false, $true)
        $bkOk = $bdb.QueryDefs.Item('qryPlain').SQL.Contains($token) -and (@($bdb.TableDefs | ForEach-Object Name) -contains "tbl$token")
        $bdb.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($dao)
    }
    Check '8. a backup copy was saved first and still holds the old text' $bkOk "$bk"
    $s = Search $token
    $d = SetDiff @('Macro|mcrFix|Action 1 (MsgBox), Argument') @($s.Rows | ForEach-Object Key)
    Check '8. afterwards the old text is left only where it must be changed by hand' (-not $d) $d
    $s = Search $new
    $expNew = @($expected | Where-Object { $_ -notlike 'Macro|*' } | ForEach-Object { $_.Replace($token, $new) })
    $d = SetDiff $expNew @($s.Rows | Where-Object { $_.Group -ne 'Code' } | ForEach-Object Key)
    Check '8. the new text is in every place the old one was (names, properties, SQL, relationship)' (-not $d) $d
    $newCode = CodeScan $new
    Check '8. code lines were changed' ($newCode.Count -eq $codeExpected.Count -and (CodeScan $token).Count -eq 0) "$($newCode.Count) vs $($codeExpected.Count)"
    $compiled = $false; try { $a.RunCommand(126); $compiled = $a.IsCompiled } catch {}
    Check '8. the database still compiles after the replace' $compiled
    $a.CloseCurrentDatabase(); Start-Sleep -Milliseconds 400
    $a.OpenCurrentDatabase($p1); [void](Run 'dsSetQuiet' @($true)); [void](Run 'dsClearCache')
    $s2 = Search $new
    Check '8. the changes are still there after closing and reopening the database' ($s2.Count -eq $s.Count -and (Search $token).Count -eq 1 -and (CodeScan $new).Count -eq $codeExpected.Count) "$($s2.Count) vs $($s.Count)"
    $a.CloseCurrentDatabase()

    # whole word + only some rows ticked
    [void](OpenCopy 'rep2.accdb')
    $s = Search $token 63 $false $true
    [void](Run 'dsTickWhere' @("ObjGroup='Form'", $false))
    $why = Run 'dsRunReplace' @('WORD2')
    $after = @((Search $token).Rows | ForEach-Object Key)
    Check '8. whole word + unticked forms: forms and longer names are left alone' ($why -eq '' -and ($after -contains 'Form|frmFix|Form, Caption') -and ($after -contains "Table|tbl$token|Table name") -and ($after -contains "Form|frmFix|Text box 'txtC', Tag") -and ($after -notcontains 'Query|qryPlain|SQL, line 3') -and ($after -notcontains "Table|tblPlain|Field 'Txt', Caption")) ($after -join '; ')

    # guards (on a fresh copy)
    $a.CloseCurrentDatabase()
    [void](OpenCopy 'rep3.accdb')
    [void](Search $token)
    Check '8. same text is refused' ((Run 'dsRunReplace' @($token)) -like '*same as*')
    Check '8. empty new text is refused' ((Run 'dsRunReplace' @('')) -like 'Type the new text*')
    $a.DoCmd.OpenForm('frmFix')
    $before2 = (Search $token).Count
    $why = Run 'dsRunReplace' @('BLOCKED')
    Check '8. an open form blocks the replace, with its name, and nothing changes' ($why -like 'Close these first*frmFix*' -and -not (Run 'dsGetBackupPath') -and (Search 'BLOCKED').Count -eq 0) $why
    $a.DoCmd.Close(2, 'frmFix', 2)
    [void](Search $token)
    $a.CurrentDb().QueryDefs.Item('qryPlain').SQL = 'SELECT 1 AS X FROM tblPlain;'
    [void](Run 'dsTickWhere' @('True', $false))
    [void](Run 'dsTickWhere' @("ObjName='qryPlain' AND WhereText Like 'SQL*'", $true))
    $why = Run 'dsRunReplace' @('STALE')
    $dump = Run 'dsResultsDump'
    Check '8. a row that changed since the search is skipped and says so' ($why -eq '' -and (Run 'dsGetReplaceCounts') -eq '0/1' -and $dump -like '*Skipped: The query has changed since the search.*') "why=[$why] $(Run 'dsGetReplaceCounts')"
    $db2 = $a.DBEngine.OpenDatabase((Join-Path $work 'DeepSearch.accda'), $false, $true)
    $h = [string]$db2.OpenRecordset("SELECT MatchHtml FROM dsResult WHERE Status Like 'Skipped*'").Fields(0).Value
    $db2.Close()
    Check '8. a row that was not changed shows the reason and its original text' ($h -like '*Not changed*The query has changed since the search*Text:*' -and $h -like "*$token*") $h
    $odd = 'It''s "new" & <b>'
    [void](Search "$token label")
    $why = Run 'dsRunReplace' @($odd)
    $s = Search $odd
    Check '8. replacement text with quotes, ampersand and angle brackets is stored exactly' ($why -eq '' -and ($s.Rows | Where-Object { $_.Key -eq "Form|frmFix|Label 'lblZ', Caption" -and $_.Text -eq $odd })) (($s.Rows | ForEach-Object { $_.Key + '=' + $_.Text }) -join '; ')

    # through the screen
    [void](Run 'dsStart')
    [void](Run 'dsSearchFor' @('caption'))
    $status = Run 'dsReplaceWith' @('heading')
    Check '8. screen: status reports rows changed and where the backup is' ($status -like 'Changed * row*Backup: *_backup_*') $status
    Check '8. screen: changed rows say Replaced in the list' ((Run 'dsResultsDump') -like '*Replaced*')
    if ($Shots) { [DsShot]::Capture([IntPtr]$a.hWndAccessApp(), (Join-Path $Shots 'ds-4-replaced.png'), 1500, 1000) }
    $a.DoCmd.Close(2, 'dsSearch', 2)
    $a.CloseCurrentDatabase()

    # ---------------------------------------------------------------- 7. real database cross-check
    # Optional: set DS_REAL_DB to a real .accdb that has a table named tblItem; a copy is searched, never the file itself.
    $invSrc = $env:DS_REAL_DB
    if (-not $SkipInventory -and $invSrc -and (Test-Path $invSrc)) {
        $inv = Join-Path $work 'inventory-copy.accdb'
        Copy-Item $invSrc $inv
        $dao = New-Object -ComObject DAO.DBEngine.120
        $db = $dao.OpenDatabase($inv)
        try { $db.Properties('StartUpForm').Value = '(none)' } catch {}
        $db.Close(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($dao)
        $a.OpenCurrentDatabase($inv)
        [void](Run 'dsSetQuiet' @($true))
        [void](Run 'dsClearCache')
        $term = 'tblItem'
        $sw = [Diagnostics.Stopwatch]::StartNew(); $s = Search $term; $first = $sw.Elapsed.TotalSeconds
        $sw.Restart(); $s2 = Search $term; $second = $sw.Elapsed.TotalSeconds
        "     inventory copy: $($s.Count) matches; first search $([math]::Round($first,1)) s, repeat $([math]::Round($second,1)) s"
        Check '7. repeat search returns the same result' ($s.Count -eq $s2.Count -and $s.Count -gt 10)
        Check '7. first search of a 42-form database finishes within 60 seconds' ($first -lt 60) "$first"
        $d = SetDiff (CodeScan $term) @($s.Rows | Where-Object { $_.Group -eq 'Code' } | ForEach-Object { "Code|$($_.Obj)|$($_.Line)" })
        Check '7. code matches equal the independent scan' (-not $d) $d
        $qExpected = @()
        foreach ($q in $a.CurrentDb().QueryDefs) {
            if ($q.Name.StartsWith('~')) { continue }
            if ($q.Name.IndexOf($term, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $qExpected += "Query|$($q.Name)|Query name" }
            $n = 0; foreach ($l in ($q.SQL -replace "`r`n", "`n").Split("`n")) { $n++; if ($l.IndexOf($term, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $qExpected += "Query|$($q.Name)|SQL, line $n" } }
        }
        $d = SetDiff $qExpected @($s.Rows | Where-Object { $_.Group -eq 'Query' -and $_.Where -ne 'Query description' } | ForEach-Object Key)
        Check "7. query matches equal the independent scan ($($qExpected.Count))" (-not $d) $d
        # forms: which forms mention the term in a text property, judged from our own export
        $fExpected = @()
        $exp = Join-Path $work 'exp'; New-Item -ItemType Directory -Force $exp | Out-Null
        foreach ($o in $a.CurrentProject.AllForms) {
            $file = Join-Path $exp ($o.Name + '.txt')
            $a.SaveAsText(2, $o.Name, $file)
            $text = [IO.File]::ReadAllText($file)
            $cut = $text.IndexOf('CodeBehindForm'); if ($cut -gt 0) { $text = $text.Substring(0, $cut) }
            $text = [regex]::Replace($text, '"\r?\n\s*"', '')     # long values are split over lines, sometimes inside a word
            $hit = $o.Name.IndexOf($term, [StringComparison]::OrdinalIgnoreCase) -ge 0
            foreach ($l in $text -split "`r?`n") { if ($l -match '^\s*(\w+ =)?"' -and $l -notmatch '^\s*(FontName|EventProcPrefix) =' -and $l.IndexOf($term, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit = $true } }
            if ($hit) { $fExpected += $o.Name }
        }
        $fActual = @($s.Rows | Where-Object { $_.Group -eq 'Form' } | ForEach-Object Obj | Sort-Object -Unique)
        $d = SetDiff ($fExpected | Sort-Object -Unique) $fActual
        Check "7. the same forms are reported as an independent scan of their exports ($($fExpected.Count) forms)" (-not $d) $d
        $err = Run 'dsGetLastError'
        Check '7. every object of the real database could be read' (-not $err) $err
        $a.CloseCurrentDatabase()
    }
} finally {
    try { $a.CloseCurrentDatabase() } catch {}
    try { $a.Quit(2) } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a)
}
""
"$script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
