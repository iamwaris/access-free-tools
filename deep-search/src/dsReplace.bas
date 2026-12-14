Option Compare Database
Option Explicit

' Deep Search for Access - replace.
' Works on the rows of the last search that are ticked. A backup copy of the database is saved before the first
' change. Anything that cannot be changed safely is skipped and says why.

Public dsBackupPath As String      ' full path of the backup made by the last replace ("" when none was made)
Public dsReplaced As Long          ' rows changed by the last replace
Public dsSkipped As Long           ' rows left alone by the last replace

Private mNew As String
Private mDb As DAO.Database
' the form, report or module that is open for editing right now
Private mKind As String            ' "form", "report", "module" or ""
Private mName As String
Private mObj As Object             ' Form / Report (design view)
Private mMod As Object             ' Module / CodeModule
Private mOk As Boolean
Private mErr As String

' Returns "" when the replace ran (see dsReplaced / dsSkipped), or a plain-language reason why nothing was done.
Public Function dsRunReplace(ByVal NewText As String) As String
    Dim rs As DAO.Recordset, blockers As String, sql As String
    On Error GoTo Fail
    dsBackupPath = "": dsReplaced = 0: dsSkipped = 0
    mNew = NewText
    If Len(dsLastTerm()) = 0 Then dsRunReplace = "Search for something first.": Exit Function
    If Len(NewText) = 0 Then dsRunReplace = "Type the new text in the Replace with box first.": Exit Function
    If StrComp(NewText, dsLastTerm(), vbBinaryCompare) = 0 Then dsRunReplace = "The new text is the same as the text you searched for.": Exit Function

    sql = "SELECT * FROM dsResult WHERE Selected = True AND Target <> '' ORDER BY " & _
          "Switch(Target='C.LINE',1,Target='Q.SQL',2,Target='Q.DESC',3,Target='D.PROP',4,Target='T.FPROP',5,Target='T.PROP',6," & _
          "Target='T.FNAME',7,Target='T.NAME',8,Target='Q.NAME',9,Target='D.NAME',10,Target='M.NAME',11,True,99), " & _
          "ObjGroup, OpenName, IIf(PropName='Name',1,0), ID"
    Set rs = CodeDb.OpenRecordset(sql, dbOpenDynaset)
    If rs.EOF Then
        rs.Close
        dsRunReplace = "Nothing is ticked. Tick the rows you want to change."
        Exit Function
    End If
    blockers = OpenTargets(rs)
    If Len(blockers) > 0 Then
        rs.Close
        dsRunReplace = "Close these first, then try again: " & blockers
        Exit Function
    End If
    If Not MakeBackup() Then
        rs.Close
        dsRunReplace = "Nothing was changed, because the backup copy could not be saved (" & dsLastError & ")."
        Exit Function
    End If

    Set mDb = CurrentDb
    rs.MoveFirst
    ApplyAll rs
    rs.Close
    Set mDb = Nothing
    Application.RefreshDatabaseWindow
    dsRunReplace = ""
    Exit Function
Fail:
    dsRunReplace = "The replace stopped: " & Err.Description
    On Error Resume Next
    CloseContainer
End Function

' Names of targeted objects that are open right now (they cannot be changed while open).
Private Function OpenTargets(ByVal rs As DAO.Recordset) As String
    Dim seen As Object, t As Long, n As String, key As String, list As String
    Set seen = CreateObject("Scripting.Dictionary")
    Do Until rs.EOF
        t = -1
        n = rs!OpenName
        Select Case rs!ObjGroup
            Case "Table": t = acTable
            Case "Query": t = acQuery
            Case "Form": t = acForm
            Case "Report": t = acReport
            Case "Macro": t = acMacro
            Case "Code"
                If Left$(n, 5) = "Form_" Then
                    t = acForm: n = Mid$(n, 6)
                ElseIf Left$(n, 7) = "Report_" Then
                    t = acReport: n = Mid$(n, 8)
                End If
        End Select
        If t >= 0 Then
            key = t & "|" & n
            If Not seen.Exists(key) Then
                seen(key) = True
                If SysCmd(acSysCmdGetObjectState, t, n) <> 0 Then list = list & IIf(Len(list) > 0, ", ", "") & n
            End If
        End If
        rs.MoveNext
    Loop
    OpenTargets = list
End Function

Private Function MakeBackup() As Boolean
    Dim src As String, dot As Long, stamp As String, n As Long
    On Error GoTo Fail
    src = CurrentProject.FullName
    dot = InStrRev(src, ".")
    stamp = Left$(src, dot - 1) & "_backup_" & Format$(Now, "yyyymmdd-hhnnss")
    dsBackupPath = stamp & Mid$(src, dot)
    n = 1
    Do While Len(Dir$(dsBackupPath)) > 0          ' never overwrite an earlier backup
        n = n + 1
        dsBackupPath = stamp & "-" & n & Mid$(src, dot)
    Loop
    CreateObject("Scripting.FileSystemObject").CopyFile src, dsBackupPath, False
    MakeBackup = True
    Exit Function
Fail:
    dsLastError = Err.Description
    dsBackupPath = ""
End Function

Private Sub ApplyAll(ByVal rs As DAO.Recordset)
    Dim key As String, cur As String
    Do Until rs.EOF
        Select Case rs!Target
            Case "C.LINE": key = "C|" & rs!OpenName
            Case "D.PROP": key = "D|" & rs!ObjGroup & "|" & rs!ObjName
            Case Else: key = ""
        End Select
        If key <> cur Then
            CloseContainer
            cur = key
            If Len(key) > 0 Then OpenContainer rs
        End If
        ApplyRow rs
        rs.MoveNext
    Loop
    CloseContainer
End Sub

' Opens the form, report or module that the next rows belong to (forms and reports hidden, in design view).
Private Sub OpenContainer(ByVal rs As DAO.Recordset)
    Dim n As String
    On Error GoTo Fail
    mOk = False: mErr = "": mKind = "": Set mObj = Nothing: Set mMod = Nothing
    n = rs!OpenName
    If rs!Target = "D.PROP" Then
        n = rs!ObjName
        If rs!ObjGroup = "Form" Then
            DoCmd.OpenForm n, acDesign, , , , acHidden
            mKind = "form": mName = n: Set mObj = Forms(n)
        Else
            DoCmd.OpenReport n, acViewDesign, , , acHidden
            mKind = "report": mName = n: Set mObj = Reports(n)
        End If
    ElseIf Left$(n, 5) = "Form_" And ObjectExists(CurrentProject.AllForms, Mid$(n, 6)) Then
        DoCmd.OpenForm Mid$(n, 6), acDesign, , , , acHidden
        mKind = "form": mName = Mid$(n, 6): Set mMod = Forms(mName).Module
    ElseIf Left$(n, 7) = "Report_" And ObjectExists(CurrentProject.AllReports, Mid$(n, 8)) Then
        DoCmd.OpenReport Mid$(n, 8), acViewDesign, , , acHidden
        mKind = "report": mName = Mid$(n, 8): Set mMod = Reports(mName).Module
    Else
        mKind = "module": mName = n: Set mMod = UserProject().VBComponents(n).CodeModule
    End If
    mOk = True
    Exit Sub
Fail:
    mErr = Err.Description
    mOk = False
End Sub

Private Function ObjectExists(ByVal col As Object, ByVal Name As String) As Boolean
    Dim o As Object
    For Each o In col
        If o.Name = Name Then ObjectExists = True: Exit Function
    Next o
End Function

' Saves and closes whatever OpenContainer opened.
Private Sub CloseContainer()
    On Error GoTo Fail
    Select Case mKind
        Case "form": DoCmd.Close acForm, mName, acSaveYes
        Case "report": DoCmd.Close acReport, mName, acSaveYes
        Case "module": DoCmd.Save acModule, mName
    End Select
Done:
    mKind = "": mName = "": Set mObj = Nothing: Set mMod = Nothing: mOk = False
    Exit Sub
Fail:
    dsLastError = dsLastError & mName & " could not be saved: " & Err.Description & vbCrLf
    Resume Done
End Sub

Private Sub ApplyRow(ByVal rs As DAO.Recordset)
    Dim oldText As String, newText As String, lines() As String, i As Long, target As Object, t As Long
    On Error GoTo Fail
    Select Case rs!Target
        Case "C.LINE"
            If Not mOk Then Mark rs, False, mErr: Exit Sub
            If rs!LineNo > mMod.CountOfLines Then Mark rs, False, "The code has changed since the search.": Exit Sub
            oldText = mMod.lines(rs!LineNo, 1)
            If Not dsHasTerm(oldText) Then Mark rs, False, "This line has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            mMod.ReplaceLine rs!LineNo, newText

        Case "Q.SQL"
            lines = Split(Replace(mDb.QueryDefs(rs!ObjName).sql, vbCrLf, vbLf), vbLf)
            i = rs!LineNo - 1
            If i > UBound(lines) Then Mark rs, False, "The query has changed since the search.": Exit Sub
            oldText = lines(i)
            If Not dsHasTerm(oldText) Then Mark rs, False, "The query has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            lines(i) = newText
            mDb.QueryDefs(rs!ObjName).sql = Join(lines, vbCrLf)

        Case "Q.DESC"
            oldText = Nz(mDb.QueryDefs(rs!ObjName).Properties("Description").Value, "")
            If Not dsHasTerm(oldText) Then Mark rs, False, "The text has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            mDb.QueryDefs(rs!ObjName).Properties("Description").Value = newText

        Case "D.PROP"
            If Not mOk Then Mark rs, False, mErr: Exit Sub
            Select Case rs!OwnerKind
                Case "object": Set target = mObj
                Case "section": Set target = mObj.Section(CStr(rs!OwnerName))
                Case Else: Set target = mObj.Controls(CStr(rs!OwnerName))
            End Select
            oldText = Nz(target.Properties(CStr(rs!PropName)).Value, "")
            If Not dsHasTerm(oldText) Then Mark rs, False, "The text has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            target.Properties(CStr(rs!PropName)).Value = newText

        Case "T.FPROP"
            Set target = mDb.TableDefs(rs!ObjName).Fields(CStr(rs!CtlName))
            oldText = Nz(target.Properties(CStr(rs!PropName)).Value, "")
            If Not dsHasTerm(oldText) Then Mark rs, False, "The text has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            target.Properties(CStr(rs!PropName)).Value = newText

        Case "T.PROP"
            Set target = mDb.TableDefs(rs!ObjName)
            oldText = Nz(target.Properties(CStr(rs!PropName)).Value, "")
            If Not dsHasTerm(oldText) Then Mark rs, False, "The text has changed since the search.": Exit Sub
            newText = dsReplaceIn(oldText, mNew)
            target.Properties(CStr(rs!PropName)).Value = newText

        Case "T.FNAME"
            oldText = rs!CtlName
            newText = dsReplaceIn(oldText, mNew)
            mDb.TableDefs(rs!ObjName).Fields(oldText).Name = newText

        Case "T.NAME", "Q.NAME", "D.NAME", "M.NAME"
            oldText = rs!ObjName
            newText = dsReplaceIn(oldText, mNew)
            Select Case rs!ObjGroup
                Case "Table": t = acTable
                Case "Query": t = acQuery
                Case "Form": t = acForm
                Case "Report": t = acReport
                Case Else: t = acMacro
            End Select
            If rs!Target = "T.NAME" Then mDb.TableDefs.Refresh
            DoCmd.Rename newText, t, oldText

        Case Else
            Mark rs, False, "This one has to be changed by hand."
            Exit Sub
    End Select
    Mark rs, True, newText
    Exit Sub
Fail:
    Mark rs, False, Err.Description
End Sub

Private Sub Mark(ByVal rs As DAO.Recordset, ByVal Done As Boolean, ByVal Text As String)
    On Error Resume Next
    rs.Edit
    rs!Selected = False
    If Done Then
        dsReplaced = dsReplaced + 1
        rs!Status = "Replaced"
        rs!MatchText = Left$(Text, 250)
        rs!MatchHtml = "<div><font color=""#3C7A5D""><strong>Replaced</strong></font>&nbsp; " & dsHtml(Left$(Text, 220)) & "</div>"
    Else
        dsSkipped = dsSkipped + 1
        rs!Status = "Skipped: " & Left$(Text, 240)
        ' keep the found text (match still marked) next to the reason, so the user sees what was refused
        Dim orig As String
        orig = Nz(rs!MatchHtml, "")
        If Left$(orig, 5) = "<div>" And Right$(orig, 6) = "</div>" Then orig = Mid$(orig, 6, Len(orig) - 11)
        rs!MatchHtml = "<div><font color=""#8C2F39""><strong>Not changed</strong></font>&nbsp; <font color=""#6B7280""><i>" & _
                       dsHtml(Left$(Text, 160)) & "</i></font>&nbsp; <strong>Text:</strong> " & orig & "</div>"
    End If
    rs.Update
End Sub
