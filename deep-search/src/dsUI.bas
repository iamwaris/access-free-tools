Option Compare Database
Option Explicit

' Deep Search for Access - screen logic. The forms have no code of their own: their events call these functions.

Private Const FRM As String = "dsSearch"
Private Const CLR_INK As Long = 3285268        ' RGB(20, 33, 50)
Private Const CLR_GARNET As Long = 3747724     ' RGB(140, 47, 57)
Private Const CLR_CHIP As Long = 14739948      ' RGB(236, 233, 224)
Private Const CLR_WHITE As Long = 16777215
Private Const CLR_SLATE As Long = 7299157      ' RGB(85, 96, 111)

Private mGroups As Variant
Public dsOpenNote As String        ' set when an object could only be selected, not opened

' Menu Add-in entry point (USysRegInfo: Expression "=dsStart()").
Public Function dsStart()
    On Error GoTo Fail
    DoCmd.OpenForm FRM
    Exit Function
Fail:
    If Not dsQuiet Then MsgBox "Deep Search could not start: " & Err.Description, vbExclamation, "Deep Search"
End Function

Private Function Groups() As Variant
    If IsEmpty(mGroups) Then mGroups = Array("Table", "Query", "Form", "Report", "Macro", "Code")
    Groups = mGroups
End Function

Public Function dsFormLoad()
    On Error Resume Next
    CodeDb.Execute "DELETE FROM dsResult"
    Forms(FRM)!sfr.Form.Requery
    ShowCounts ""
    SetStatus "Type a word, a field name or a table name, then press Enter. Searching does not change anything."
End Function

' Search button / Enter key.
Public Function dsDoSearch()
    Dim f As Form, term As String, lookIn As Long, n As Long, started As Single, msg As String
    On Error GoTo Fail
    Set f = Forms(FRM)
    term = ""
    On Error Resume Next
    If f.ActiveControl.Name = "txtTerm" Then term = f!txtTerm.Text
    On Error GoTo Fail
    If Len(term) = 0 Then term = Nz(f!txtTerm.Value, "")
    term = Trim$(term)
    If Len(term) = 0 Then
        SetStatus "Type something to search for first."
        Exit Function
    End If
    If f!chkTables Then lookIn = lookIn Or DS_TABLES
    If f!chkQueries Then lookIn = lookIn Or DS_QUERIES
    If f!chkForms Then lookIn = lookIn Or DS_FORMS
    If f!chkReports Then lookIn = lookIn Or DS_REPORTS
    If f!chkMacros Then lookIn = lookIn Or DS_MACROS
    If f!chkCode Then lookIn = lookIn Or DS_CODE
    If lookIn = 0 Then
        SetStatus "Tick at least one place to look in."
        Exit Function
    End If

    SetStatus "Searching..."
    DoCmd.Hourglass True
    started = Timer
    n = dsRunSearch(term, lookIn, Nz(f!chkCase, False), Nz(f!chkWhole, False))
    DoCmd.Hourglass False

    f!sfr.Form.FilterOn = False
    f!sfr.Form.Requery
    ShowCounts "All"
    If n = 0 Then
        msg = "Nothing found for """ & term & """. Check the spelling, or untick Match case and Whole word."
    Else
        msg = n & IIf(n = 1, " match", " matches") & " for """ & term & """ in " & ObjectCount() & _
              IIf(ObjectCount() = 1, " object", " objects") & ". Double-click a row, or press Open, to go there."
        If dsTruncated Then msg = "Showing the first " & DS_MAX_RESULTS & " matches for """ & term & """. Narrow the search to see the rest."
    End If
    If Len(dsLastError) > 0 Then msg = msg & " Some objects could not be read (see How it works)."
    SetStatus msg
    Exit Function
Fail:
    DoCmd.Hourglass False
    SetStatus "The search stopped: " & Err.Description
End Function

Private Function ObjectCount() As Long
    Dim rs As DAO.Recordset
    Set rs = CodeDb.OpenRecordset("SELECT Count(*) FROM (SELECT DISTINCT ObjGroup, ObjName FROM dsResult)", dbOpenSnapshot)
    ObjectCount = rs(0)
    rs.Close
End Function

Private Sub SetStatus(ByVal Text As String)
    On Error Resume Next
    Forms(FRM)!lblStatus.Caption = Text
End Sub

' Puts the counts on the filter chips and highlights the active one.
Private Sub ShowCounts(ByVal Active As String)
    Dim f As Form, rs As DAO.Recordset, g As Variant, total As Long, n As Long, counts As Object
    On Error Resume Next
    Set f = Forms(FRM)
    Set counts = CreateObject("Scripting.Dictionary")
    Set rs = CodeDb.OpenRecordset("SELECT ObjGroup, Count(*) AS N FROM dsResult GROUP BY ObjGroup", dbOpenSnapshot)
    Do Until rs.EOF
        counts(CStr(rs!ObjGroup)) = CLng(rs!n)
        total = total + rs!n
        rs.MoveNext
    Loop
    rs.Close
    StyleChip f!cmdChipAll, "All", total, (Active = "All")
    For Each g In Groups()
        n = 0
        If counts.Exists(CStr(g)) Then n = counts(CStr(g))
        StyleChip f.Controls("cmdChip" & g), ChipWord(CStr(g)), n, (Active = CStr(g))
    Next g
End Sub

Private Function ChipWord(ByVal g As String) As String
    Select Case g
        Case "Query": ChipWord = "Queries"
        Case "Code": ChipWord = "Code"
        Case Else: ChipWord = g & "s"
    End Select
End Function

Private Sub StyleChip(ByVal c As Control, ByVal Word As String, ByVal n As Long, ByVal IsActive As Boolean)
    On Error Resume Next
    c.Caption = Word & "  " & n
    c.Enabled = (n > 0) Or (Word = "All")
    c.BackColor = IIf(IsActive, CLR_INK, CLR_CHIP)
    c.ForeColor = IIf(IsActive, CLR_WHITE, IIf(n > 0, CLR_INK, CLR_SLATE))
    c.HoverColor = IIf(IsActive, CLR_INK, CLR_WHITE)
    c.HoverForeColor = IIf(IsActive, CLR_WHITE, CLR_GARNET)
    c.FontBold = IsActive
End Sub

' Filter chips. Group = "All", "Table", "Query", "Form", "Report", "Macro" or "Code".
Public Function dsFilter(ByVal Group As String)
    Dim sf As Form
    On Error GoTo Fail
    Set sf = Forms(FRM)!sfr.Form
    Forms(FRM)!txtTerm.SetFocus
    If Group = "All" Then
        sf.FilterOn = False
    Else
        sf.Filter = "ObjGroup='" & Group & "'"
        sf.FilterOn = True
    End If
    ShowCounts Group
    Exit Function
Fail:
    SetStatus "The list could not be filtered: " & Err.Description
End Function

' Double-click on a row, the row's Open button, or "Open selected".
Public Function dsOpenCurrent()
    Dim sf As Form
    On Error GoTo Fail
    Set sf = Forms(FRM)!sfr.Form
    If sf.Recordset.RecordCount = 0 Then
        SetStatus "There is nothing to open yet. Run a search first."
        Exit Function
    End If
    If Not dsOpenResult(sf!ObjGroup, sf!OpenName, Nz(sf!CtlName, ""), Nz(sf!LineNo, 0)) Then
        SetStatus sf!ObjName & " could not be opened: " & dsLastError
    ElseIf Len(dsOpenNote) > 0 Then
        SetStatus dsOpenNote
    End If
    Exit Function
Fail:
    SetStatus "That result could not be opened: " & Err.Description
End Function

' Opens an object of the user's database in design view at the place of the match. True when it opened.
Public Function dsOpenResult(ByVal Group As String, ByVal ObjName As String, Optional ByVal CtlName As String = "", _
                             Optional ByVal LineNo As Long = 0) As Boolean
    Dim c As Control, pane As Object
    On Error GoTo Fail
    dsOpenNote = ""
    Select Case Group
        Case "Table"
            DoCmd.OpenTable ObjName, acViewDesign
        Case "Query"
            DoCmd.OpenQuery ObjName, acViewDesign
        Case "Form"
            DoCmd.OpenForm ObjName, acDesign
            If Len(CtlName) > 0 Then
                On Error Resume Next
                For Each c In Forms(ObjName).Controls
                    c.InSelection = (c.Name = CtlName)
                Next c
                On Error GoTo Fail
            End If
        Case "Report"
            DoCmd.OpenReport ObjName, acViewDesign
            If Len(CtlName) > 0 Then
                On Error Resume Next
                For Each c In Reports(ObjName).Controls
                    c.InSelection = (c.Name = CtlName)
                Next c
                On Error GoTo Fail
            End If
        Case "Macro"
            DoCmd.SelectObject acMacro, ObjName, True
            On Error Resume Next
            DoCmd.RunCommand acCmdDesignView
            If Err.Number <> 0 Then
                Err.Clear
                dsOpenNote = "Macro " & ObjName & " is selected in the Navigation Pane. Right-click it and choose Design View."
            End If
            On Error GoTo Fail
        Case "Code"
            DoCmd.OpenModule ObjName
            If LineNo > 0 Then
                On Error Resume Next
                Set pane = Application.VBE.ActiveCodePane
                pane.SetSelection LineNo, 1, LineNo, Len(pane.CodeModule.lines(LineNo, 1)) + 1
                On Error GoTo Fail
            End If
        Case Else
            Err.Raise vbObjectError + 1, , "Unknown result type " & Group
    End Select
    dsOpenResult = True
    Exit Function
Fail:
    dsLastError = Err.Description
    dsOpenResult = False
End Function

' Saves the result list as a CSV file that opens in Excel. Path is asked for unless one is passed in.
Public Function dsExportCsv(Optional ByVal Path As String = "") As Boolean
    Dim rs As DAO.Recordset, dlg As Object, stm As Object, row As String
    On Error GoTo Fail
    Set rs = CodeDb.OpenRecordset("SELECT ObjGroup, ObjName, WhereText, LineNo, MatchText FROM dsResult ORDER BY ID", dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        SetStatus "There are no results to save yet."
        Exit Function
    End If
    If Len(Path) = 0 Then
        Set dlg = Application.FileDialog(2)                 ' msoFileDialogSaveAs
        dlg.Title = "Save the result list"
        dlg.InitialFileName = CurrentProject.Path & "\Deep Search results.csv"
        If dlg.Show = 0 Then rs.Close: Exit Function
        Path = dlg.SelectedItems(1)
        If LCase$(Right$(Path, 4)) <> ".csv" Then Path = Path & ".csv"
    End If
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.Open
    stm.WriteText "Type,Object,Where,Line,Text" & vbCrLf
    Do Until rs.EOF
        row = Csv(rs!ObjGroup) & "," & Csv(rs!ObjName) & "," & Csv(rs!WhereText) & "," & _
              IIf(Nz(rs!LineNo, 0) > 0, rs!LineNo, "") & "," & Csv(Nz(rs!MatchText, ""))
        stm.WriteText row & vbCrLf
        rs.MoveNext
    Loop
    rs.Close
    stm.SaveToFile Path, 2
    stm.Close
    SetStatus "Saved to " & Path
    dsExportCsv = True
    Exit Function
Fail:
    SetStatus "The list could not be saved: " & Err.Description
End Function

Private Function Csv(ByVal v As Variant) As String
    Csv = """" & Replace(Nz(v, ""), """", """""") & """"
End Function

Public Function dsHelp()
    Dim msg As String
    msg = "Deep Search looks for your word in the design of this database:" & vbCrLf & vbCrLf & _
          "  Tables: table and field names, captions, default values, validation rules, lookups, relationships" & vbCrLf & _
          "  Queries: names and SQL" & vbCrLf & _
          "  Forms and reports: every property of the form, its sections and controls, and embedded macros" & vbCrLf & _
          "  Macros: actions and arguments" & vbCrLf & _
          "  Code: every line of VBA in modules, forms and reports" & vbCrLf & vbCrLf & _
          "It does not search the data stored in your tables. Searching never changes anything." & vbCrLf & vbCrLf & _
          "To replace: search, untick any row you want to keep, type the new text and press Replace ticked." & vbCrLf & _
          "A backup copy of the database is saved first. To undo, close this database and use the backup copy." & vbCrLf & vbCrLf & _
          "Tip: before you rename a field or a query, search for its name here to see everything that uses it." & vbCrLf & vbCrLf & _
          "Version " & DS_VERSION & ". Free from msaccessexpert.com."
    If Len(dsLastError) > 0 Then msg = msg & vbCrLf & vbCrLf & "Could not be read in the last search:" & vbCrLf & Left$(dsLastError, 600)
    If dsQuiet Then
        dsHelp = msg
    Else
        MsgBox msg, vbInformation, "How Deep Search works"
    End If
End Function

' Opens the screen if needed, puts Term in the box and runs the search. Returns the number of rows in the list.
Public Function dsSearchFor(ByVal Term As String) As Long
    On Error GoTo Fail
    If SysCmd(acSysCmdGetObjectState, acForm, FRM) = 0 Then DoCmd.OpenForm FRM
    Forms(FRM)!txtTerm.Value = Term
    dsDoSearch
    dsSearchFor = dsVisibleCount()
    Exit Function
Fail:
    dsLastError = Err.Description
    dsSearchFor = -1
End Function

' Number of rows the list is showing right now (after any chip filter).
Public Function dsVisibleCount() As Long
    Dim rs As DAO.Recordset
    On Error GoTo Fail
    Set rs = Forms(FRM)!sfr.Form.RecordsetClone
    If Not (rs.BOF And rs.EOF) Then rs.MoveLast
    dsVisibleCount = rs.RecordCount
    Exit Function
Fail:
    dsVisibleCount = -1
End Function

' "Replace ticked" button.
Public Function dsDoReplace()
    Dim f As Form, newText As String, n As Long, objs As Long, rs As DAO.Recordset, msg As String, why As String
    On Error GoTo Fail
    Set f = Forms(FRM)
    If f!sfr.Form.Dirty Then f!sfr.Form.Dirty = False
    newText = ""
    On Error Resume Next
    If f.ActiveControl.Name = "txtReplace" Then newText = f!txtReplace.Text
    On Error GoTo Fail
    If Len(newText) = 0 Then newText = Nz(f!txtReplace.Value, "")
    If Len(dsLastTerm()) = 0 Then SetStatus "Search first. Then tick the rows to change and press Replace ticked.": Exit Function
    If Len(newText) = 0 Then SetStatus "Type the new text in the Replace with box first.": Exit Function

    Set rs = CodeDb.OpenRecordset("SELECT Count(*) FROM dsResult WHERE Selected = True AND Target <> ''", dbOpenSnapshot)
    n = rs(0): rs.Close
    If n = 0 Then SetStatus "Nothing is ticked. Tick the rows you want to change.": Exit Function
    If Not dsQuiet Then
        msg = "Replace """ & dsLastTerm() & """ with """ & newText & """ in " & n & IIf(n = 1, " ticked row?", " ticked rows?") & vbCrLf & vbCrLf & _
              "A backup copy of this database is saved first, next to the original file." & vbCrLf & _
              "Rows that cannot be changed safely are skipped and will say why."
        If MsgBox(msg, vbQuestion + vbOKCancel + vbDefaultButton2, "Deep Search") <> vbOK Then SetStatus "Nothing was changed.": Exit Function
    End If

    SetStatus "Replacing..."
    DoCmd.Hourglass True
    why = dsRunReplace(newText)
    DoCmd.Hourglass False
    f!sfr.Form.Requery
    If Len(why) > 0 Then
        SetStatus why
    Else
        msg = "Changed " & dsReplaced & IIf(dsReplaced = 1, " row", " rows") & "."
        If dsSkipped > 0 Then msg = msg & " " & dsSkipped & " not changed: the reason is shown in each row."
        msg = msg & " Backup: " & dsBackupPath
        SetStatus msg
    End If
    Exit Function
Fail:
    DoCmd.Hourglass False
    SetStatus "The replace stopped: " & Err.Description
End Function

' For the tests and for calling from code: puts NewText in the Replace with box and runs the replace.
' Returns the status line.
Public Function dsReplaceWith(ByVal NewText As String) As String
    On Error Resume Next
    Forms(FRM)!txtReplace.Value = NewText
    dsDoReplace
    dsReplaceWith = Forms(FRM)!lblStatus.Caption
End Function

' Tick all / Untick all (only rows that can be replaced, and only the group that is showing).
Public Function dsTick(ByVal Ticked As Boolean)
    Dim sf As Form, crit As String
    On Error GoTo Fail
    Set sf = Forms(FRM)!sfr.Form
    If sf.Dirty Then sf.Dirty = False
    crit = "Target <> ''"
    If sf.FilterOn And Len(sf.Filter) > 0 Then crit = crit & " AND (" & sf.Filter & ")"
    CodeDb.Execute "UPDATE dsResult SET Selected = " & IIf(Ticked, "True", "False") & " WHERE " & crit, dbFailOnError
    sf.Requery
    Exit Function
Fail:
    SetStatus "The ticks could not be changed: " & Err.Description
End Function

' Called before a tick box changes. Returns True to refuse the tick (the row cannot be replaced automatically).
Public Function dsTickGuard() As Boolean
    Dim sf As Form
    On Error Resume Next
    Set sf = Forms(FRM)!sfr.Form
    If Len(Nz(sf!Target, "")) = 0 Then
        dsTickGuard = True
        SetStatus "This one has to be changed by hand (press Open). Macro actions, embedded macros, linked tables and relationships are not changed automatically."
    End If
End Function

' For the tests: tick or untick the rows that match a filter such as "ObjGroup='Form'".
Public Function dsTickWhere(ByVal Criteria As String, ByVal Ticked As Boolean) As Long
    Dim db As DAO.Database
    Set db = CodeDb
    db.Execute "UPDATE dsResult SET Selected = " & IIf(Ticked, "True", "False") & " WHERE Target <> '' AND (" & Criteria & ")", dbFailOnError
    dsTickWhere = db.RecordsAffected
End Function

Public Function dsGetBackupPath() As String
    dsGetBackupPath = dsBackupPath
End Function

Public Function dsGetReplaceCounts() As String
    dsGetReplaceCounts = dsReplaced & "/" & dsSkipped
End Function

' Lets the tests switch message boxes off.
Public Function dsSetQuiet(ByVal Quiet As Boolean) As Boolean
    dsQuiet = Quiet
    dsSetQuiet = True
End Function

Public Function dsGetLastError() As String
    dsGetLastError = dsLastError
End Function
