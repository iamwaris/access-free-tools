Option Compare Database
Option Explicit

' Deep Search for Access - search engine.
' Reads the design of the database that is open in Access (CurrentDb / CurrentProject) and writes the matches
' into the add-in's own table dsResult (CodeDb). It never writes to the user's database.

Public Const DS_VERSION As String = "1.1.1"
Public Const DS_MAX_RESULTS As Long = 5000

' Look-in flags
Public Const DS_TABLES As Long = 1
Public Const DS_QUERIES As Long = 2
Public Const DS_FORMS As Long = 4
Public Const DS_REPORTS As Long = 8
Public Const DS_MACROS As Long = 16
Public Const DS_CODE As Long = 32
Public Const DS_ALL As Long = 63

Public dsQuiet As Boolean          ' True = never show a message box (set by the automated tests)
Public dsLastError As String       ' objects that could not be read in the last search
Public dsTruncated As Boolean      ' True when the last search hit DS_MAX_RESULTS

Private mTerm As String
Private mTermLen As Long
Private mCompare As VbCompareMethod
Private mWhole As Boolean
Private mCount As Long
Private mRs As DAO.Recordset
Private mCacheDir As String
' How the next result could be replaced (see dsReplace): set with Meta before each Check / AddResult.
Private mTarget As String
Private mProp As String
Private mOwnerKind As String
Private mOwnerName As String

' ---------------------------------------------------------------------------------------------------------------
' Entry point. Returns the number of matches (0 or more), or -1 when the term is empty.
' ---------------------------------------------------------------------------------------------------------------
Public Function dsRunSearch(ByVal Term As String, Optional ByVal LookIn As Long = DS_ALL, _
                            Optional ByVal MatchCase As Boolean = False, _
                            Optional ByVal WholeWord As Boolean = False) As Long
    On Error GoTo Fail
    dsLastError = ""
    dsTruncated = False
    mCount = 0
    CodeDb.Execute "DELETE FROM dsResult", dbFailOnError
    If Len(Term) = 0 Then mTerm = "": mTermLen = 0: dsRunSearch = -1: Exit Function

    Meta
    mTerm = Term
    mTermLen = Len(Term)
    mCompare = IIf(MatchCase, vbBinaryCompare, vbTextCompare)
    mWhole = WholeWord
    Set mRs = CodeDb.OpenRecordset("dsResult", dbOpenDynaset, dbAppendOnly)

    If (LookIn And DS_TABLES) <> 0 Then SearchTables
    If (LookIn And DS_QUERIES) <> 0 Then SearchQueries
    If (LookIn And DS_FORMS) <> 0 Then SearchDesignObjects acForm
    If (LookIn And DS_REPORTS) <> 0 Then SearchDesignObjects acReport
    If (LookIn And DS_MACROS) <> 0 Then SearchMacros
    If (LookIn And DS_CODE) <> 0 Then SearchCode

Done:
    On Error Resume Next
    If Not mRs Is Nothing Then mRs.Close
    Set mRs = Nothing
    SysCmd acSysCmdClearStatus
    dsRunSearch = mCount
    Exit Function
Fail:
    dsLastError = dsLastError & "Search stopped: " & Err.Description & vbCrLf
    Resume Done
End Function

' Tab-separated dump of the results, one per line. Used by the automated tests and the CSV export.
Public Function dsResultsDump() As String
    Dim rs As DAO.Recordset, s As String
    Set rs = CodeDb.OpenRecordset("SELECT ObjGroup, ObjName, WhereText, LineNo, MatchText, Target, Status FROM dsResult ORDER BY ID", dbOpenSnapshot)
    Do Until rs.EOF
        s = s & rs!ObjGroup & vbTab & rs!ObjName & vbTab & rs!WhereText & vbTab & rs!LineNo & vbTab & _
            Replace(Replace(Nz(rs!MatchText, ""), vbTab, " "), vbCrLf, " ") & vbTab & Nz(rs!Target, "") & vbTab & Nz(rs!Status, "") & vbLf
        rs.MoveNext
    Loop
    rs.Close
    dsResultsDump = s
End Function

' ---------------------------------------------------------------------------------------------------------------
' Matching
' ---------------------------------------------------------------------------------------------------------------
' Position of the first match in Text at or after Start, or 0.
Private Function FindIn(ByRef Text As String, Optional ByVal Start As Long = 1) As Long
    Dim p As Long
    If Len(Text) < mTermLen Then Exit Function
    p = InStr(Start, Text, mTerm, mCompare)
    If Not mWhole Then FindIn = p: Exit Function
    Do While p > 0
        If IsBoundary(Text, p - 1) And IsBoundary(Text, p + mTermLen) Then FindIn = p: Exit Function
        p = InStr(p + 1, Text, mTerm, mCompare)
    Loop
End Function

Private Function IsBoundary(ByRef Text As String, ByVal Pos As Long) As Boolean
    Dim c As Long
    If Pos < 1 Or Pos > Len(Text) Then IsBoundary = True: Exit Function
    c = AscW(Mid$(Text, Pos, 1))
    ' letters, digits and underscore are "word" characters
    If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or c = 95 Or c > 127 Or c < 0 Then
        IsBoundary = False
    Else
        IsBoundary = True
    End If
End Function

Private Sub Check(ByVal Group As String, ByVal ObjName As String, ByVal WhereText As String, ByVal Value As String, _
                  Optional ByVal LineNo As Long = 0, Optional ByVal CtlName As String = "", _
                  Optional ByVal OpenName As String = "")
    Dim p As Long
    If Len(Value) = 0 Then Exit Sub
    p = FindIn(Value)
    If p > 0 Then AddResult Group, ObjName, WhereText, Value, p, LineNo, CtlName, OpenName
End Sub

' Target "" = cannot be replaced automatically. Otherwise one of the codes that dsReplace understands.
Private Sub Meta(Optional ByVal Target As String = "", Optional ByVal PropName As String = "", _
                 Optional ByVal OwnerKind As String = "", Optional ByVal OwnerName As String = "")
    mTarget = Target: mProp = PropName: mOwnerKind = OwnerKind: mOwnerName = OwnerName
End Sub

' True when Text contains the term of the last search (same options).
Public Function dsHasTerm(ByVal Text As String) As Boolean
    If mTermLen = 0 Then Exit Function
    dsHasTerm = (FindIn(Text) > 0)
End Function

' Text with every match of the last search term replaced by NewText.
Public Function dsReplaceIn(ByVal Text As String, ByVal NewText As String) As String
    Dim p As Long, start As Long, out As String
    If mTermLen = 0 Then dsReplaceIn = Text: Exit Function
    start = 1
    p = FindIn(Text, start)
    Do While p > 0
        out = out & Mid$(Text, start, p - start) & NewText
        start = p + mTermLen
        p = FindIn(Text, start)
    Loop
    dsReplaceIn = out & Mid$(Text, start)
End Function

Public Function dsLastTerm() As String
    dsLastTerm = mTerm
End Function

Public Function dsHtml(ByVal s As String) As String
    dsHtml = Html(Flat(s))
End Function

Private Sub AddResult(ByVal Group As String, ByVal ObjName As String, ByVal WhereText As String, ByRef Value As String, _
                      ByVal Pos As Long, ByVal LineNo As Long, ByVal CtlName As String, ByVal OpenName As String)
    Dim first As Long, snippet As String, pre As String, hit As String, post As String
    If mCount >= DS_MAX_RESULTS Then dsTruncated = True: Exit Sub

    ' Keep about 70 characters before the match and 150 after it.
    first = Pos - 70
    If first < 1 Then first = 1
    pre = Mid$(Value, first, Pos - first)
    hit = Mid$(Value, Pos, mTermLen)
    post = Mid$(Value, Pos + mTermLen, 150)
    If first = 1 Then pre = LTrim$(pre) Else pre = "..." & pre
    If Pos + mTermLen + 150 <= Len(Value) Then post = post & "..."
    snippet = Flat(pre & hit & post)

    mRs.AddNew
    mRs!ObjGroup = Group
    mRs!ObjName = Left$(ObjName, 255)
    mRs!WhereText = Left$(WhereText, 255)
    mRs!LineNo = LineNo
    mRs!CtlName = Left$(CtlName, 255)
    mRs!OpenName = Left$(IIf(Len(OpenName) > 0, OpenName, ObjName), 255)
    mRs!MatchText = snippet
    mRs!Target = mTarget
    mRs!PropName = Left$(mProp, 64)
    mRs!OwnerKind = mOwnerKind
    mRs!OwnerName = Left$(mOwnerName, 255)
    mRs!Selected = (Len(mTarget) > 0)
    mRs!MatchHtml = "<div>" & Html(Flat(pre)) & "<font color=""#8C2F39""><strong>" & Html(Flat(hit)) & "</strong></font>" & Html(Flat(post)) & "</div>"
    mRs.Update
    mCount = mCount + 1
End Sub

Private Function Flat(ByVal s As String) As String
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    Flat = Replace(s, vbTab, " ")
End Function

Private Function Html(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    Html = Replace(s, ">", "&gt;")
End Function

Private Sub Progress(ByVal Text As String)
    On Error Resume Next
    SysCmd acSysCmdSetStatus, "Deep Search: " & Text
End Sub

Private Sub Note(ByVal Text As String)
    dsLastError = dsLastError & Text & vbCrLf
End Sub

' ---------------------------------------------------------------------------------------------------------------
' Tables and relationships
' ---------------------------------------------------------------------------------------------------------------
Private Sub SearchTables()
    Dim db As DAO.Database, td As DAO.TableDef, fld As DAO.Field, rel As DAO.Relation, rf As DAO.Field
    Dim n As String, v As Variant, pairs As String, isLinked As Boolean
    Set db = CurrentDb
    Progress "tables"
    For Each td In db.TableDefs
        n = td.Name
        If Not IsHiddenName(n) Then
            isLinked = (Len(td.Connect) > 0)
            Meta "T.NAME"
            Check "Table", n, "Table name", n
            Meta
            If isLinked Then Check "Table", n, "Linked table source", td.Connect & " " & td.SourceTableName
            Meta IIf(isLinked, "", "T.PROP"), "Description"
            Check "Table", n, "Table description", PropText(td, "Description")
            Meta IIf(isLinked, "", "T.PROP"), "ValidationRule"
            Check "Table", n, "Table validation rule", td.ValidationRule
            Meta IIf(isLinked, "", "T.PROP"), "ValidationText"
            Check "Table", n, "Table validation text", td.ValidationText
            For Each fld In td.Fields
                ' a linked table's design belongs to the other database: report it, but do not offer to change it
                Meta IIf(isLinked, "", "T.FNAME")
                Check "Table", n, "Field name", fld.Name, , fld.Name
                For Each v In Array("Caption", "Description", "DefaultValue", "ValidationRule", "ValidationText", "RowSource", "Format", "InputMask", "Expression")
                    Meta IIf(isLinked Or v = "Expression", "", "T.FPROP"), CStr(v)
                    Check "Table", n, "Field '" & fld.Name & "', " & Friendly(CStr(v)), PropText(fld, CStr(v)), , fld.Name
                Next v
            Next fld
        End If
    Next td
    For Each rel In db.Relations
        If Not IsHiddenName(rel.Table) Then
            pairs = ""
            For Each rf In rel.Fields
                pairs = pairs & IIf(Len(pairs) > 0, ", ", "") & rel.Table & "." & rf.Name & " = " & rel.ForeignTable & "." & rf.ForeignName
            Next rf
            Meta            ' follows the table and field names by itself
            Check "Table", rel.ForeignTable, "Relationship with " & rel.Table, pairs
        End If
    Next rel
End Sub

Private Function IsHiddenName(ByVal n As String) As Boolean
    IsHiddenName = (Left$(n, 4) = "MSys") Or (Left$(n, 4) = "USys") Or (Left$(n, 1) = "~") Or (Left$(n, 2) = "f_")
End Function

Private Function PropText(ByVal Obj As Object, ByVal PropName As String) As String
    Dim p As DAO.Property
    On Error Resume Next
    PropText = ""
    Set p = Obj.Properties(PropName)
    If p Is Nothing Then Exit Function
    ' a query shows the description of its source table as an inherited property: that is not the query's own text
    If p.Inherited Then Exit Function
    PropText = Nz(p.Value, "")
End Function

' ---------------------------------------------------------------------------------------------------------------
' Queries
' ---------------------------------------------------------------------------------------------------------------
Private Sub SearchQueries()
    Dim db As DAO.Database, qd As DAO.QueryDef, lines() As String, i As Long, sql As String
    Set db = CurrentDb
    Progress "queries"
    For Each qd In db.QueryDefs
        If Left$(qd.Name, 1) <> "~" Then
            Meta "Q.NAME"
            Check "Query", qd.Name, "Query name", qd.Name
            Meta "Q.DESC"
            Check "Query", qd.Name, "Query description", PropText(qd, "Description")
            Meta "Q.SQL"
            sql = qd.sql
            If FindIn(sql) > 0 Then
                lines = Split(Replace(sql, vbCrLf, vbLf), vbLf)
                For i = 0 To UBound(lines)
                    Check "Query", qd.Name, "SQL, line " & (i + 1), lines(i), i + 1
                Next i
            End If
        End If
    Next qd
End Sub

' ---------------------------------------------------------------------------------------------------------------
' Forms and reports (parsed from the SaveAsText export)
' ---------------------------------------------------------------------------------------------------------------
Private Sub SearchDesignObjects(ByVal ObjType As AcObjectType)
    Dim ao As AccessObject, col As Object, group As String, text As String
    If ObjType = acForm Then
        Set col = CurrentProject.AllForms: group = "Form"
    Else
        Set col = CurrentProject.AllReports: group = "Report"
    End If
    For Each ao In col
        If Left$(ao.Name, 1) <> "~" Then
            Progress LCase$(group) & " " & ao.Name
            Meta "D.NAME"
            Check group, ao.Name, group & " name", ao.Name
            text = ExportText(ObjType, ao.Name, ao.DateModified)
            ' No quick "is the word anywhere in the file" test here: the export escapes quotes and splits long
            ' values over several lines, so the raw text can miss a match that the parsed values contain.
            If Len(text) > 0 Then ParseDesign group, ao.Name, text
        End If
    Next ao
End Sub

Private Sub ParseDesign(ByVal group As String, ByVal ObjName As String, ByRef text As String)
    Dim lines() As String, i As Long, n As Long, t As String, eq As Long
    Dim depth As Long, blkType() As String, blkName() As String, blkId() As Long, nextId As Long
    Dim prop As String, value As String, j As Long
    ' matches are buffered until the end, because a control's Name can come after the property that matched
    Dim hitCount As Long, hBlk() As Long, hProp() As String, hValue() As String, hLine() As Long
    Dim names As Object, types As Object
    Set names = CreateObject("Scripting.Dictionary")
    Set types = CreateObject("Scripting.Dictionary")

    lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
    n = UBound(lines)
    ReDim blkType(0 To 64): ReDim blkName(0 To 64): ReDim blkId(0 To 64)
    ReDim hBlk(0 To 15): ReDim hProp(0 To 15): ReDim hValue(0 To 15): ReDim hLine(0 To 15)
    depth = 0

    i = 0
    Do While i <= n
        t = Trim$(lines(i))
        If Left$(t, 10) = "CodeBehind" Then Exit Do          ' the VBA part is searched through the VBE instead
        If t = "End" Then
            If depth > 0 Then depth = depth - 1
        ElseIf t = "Begin" Or Left$(t, 6) = "Begin " Then
            depth = depth + 1
            If depth > UBound(blkType) Then
                ReDim Preserve blkType(0 To depth + 32): ReDim Preserve blkName(0 To depth + 32): ReDim Preserve blkId(0 To depth + 32)
            End If
            nextId = nextId + 1
            blkId(depth) = nextId
            blkType(depth) = Trim$(Mid$(t, 7))
            types(nextId) = blkType(depth)
        Else
            eq = InStr(t, " =")
            If eq > 1 Then
                prop = Left$(t, eq - 1)
                value = LTrim$(Mid$(t, eq + 2))
                If value = "Begin" Then
                    ' property block: binary data (0x...) or an embedded macro (text lines)
                    i = i + 1
                    Do While i <= n
                        t = Trim$(lines(i))
                        If t = "End" Then Exit Do
                        If Left$(t, 2) <> "0x" Then
                            eq = InStr(t, " =")
                            If eq > 1 Then
                                value = LTrim$(Mid$(t, eq + 2))
                                If Left$(value, 1) = """" Then
                                    value = Unquote(value)
                                    If FindIn(value) > 0 Then GoSub Buffer_EmbeddedMacro
                                End If
                            End If
                        End If
                        i = i + 1
                    Loop
                ElseIf Left$(value, 1) = """" Then
                    value = Unquote(value)
                    ' long strings continue on the following lines, each one in quotes
                    Do While i < n
                        If Left$(Trim$(lines(i + 1)), 1) <> """" Then Exit Do
                        i = i + 1
                        value = value & Unquote(Trim$(lines(i)))
                    Loop
                    If prop = "Name" Then names(blkId(depth)) = value
                    If Not SkipProp(prop) Then
                        If FindIn(value) > 0 Then GoSub Buffer_Property
                    End If
                End If
            End If
        End If
        i = i + 1
    Loop

    For j = 0 To hitCount - 1
        EmitDesignHit group, ObjName, CStr(types(hBlk(j))), NzDict(names, hBlk(j)), hProp(j), hValue(j)
    Next j
    Exit Sub

Buffer_Property:
    If hitCount > UBound(hBlk) Then GoSub Grow
    hBlk(hitCount) = blkId(depth): hProp(hitCount) = prop: hValue(hitCount) = value: hLine(hitCount) = i + 1
    hitCount = hitCount + 1
    Return
Buffer_EmbeddedMacro:
    If hitCount > UBound(hBlk) Then GoSub Grow
    hBlk(hitCount) = blkId(depth): hProp(hitCount) = Replace(prop, "EmMacro", "") & "|macro": hValue(hitCount) = value: hLine(hitCount) = i + 1
    hitCount = hitCount + 1
    Return
Grow:
    ReDim Preserve hBlk(0 To hitCount * 2 + 15): ReDim Preserve hProp(0 To hitCount * 2 + 15)
    ReDim Preserve hValue(0 To hitCount * 2 + 15): ReDim Preserve hLine(0 To hitCount * 2 + 15)
    Return
End Sub

Private Function NzDict(ByVal d As Object, ByVal key As Long) As String
    If d.Exists(key) Then NzDict = d(key)
End Function

Private Sub EmitDesignHit(ByVal group As String, ByVal ObjName As String, ByVal blockType As String, ByVal blockName As String, _
                          ByVal prop As String, ByRef value As String)
    Dim owner As String, what As String, ctl As String, p As Long, kind As String
    p = InStr(prop, "|macro")
    If p > 0 Then
        what = Friendly(Left$(prop, p - 1)) & " (embedded macro)"
    ElseIf prop = "Name" Then
        what = "Name"
    Else
        what = Friendly(prop)
    End If
    Select Case blockType
        Case "Form", "Report"
            owner = group
            kind = "object"
        Case "Section", "FormHeader", "FormFooter", "PageHeader", "PageFooter", "BreakLevel", "BreakHeader", "BreakFooter"
            owner = IIf(Len(blockName) > 0, "Section '" & blockName & "'", "Section")
            If Len(blockName) > 0 And blockType <> "BreakLevel" Then kind = "section"
        Case ""
            owner = group
        Case Else
            If Len(blockName) = 0 Then Exit Sub        ' default control styles at the top of the export: not real controls
            owner = ControlWord(blockType) & " '" & blockName & "'"
            ctl = blockName
            kind = "control"
    End Select
    ' embedded macros and unnamed blocks are reported but have to be changed by hand
    If p > 0 Or Len(kind) = 0 Then Meta Else Meta "D.PROP", prop, kind, blockName
    AddResult group, ObjName, owner & ", " & what, value, FindIn(value), 0, ctl, ""
End Sub

Private Function SkipProp(ByVal prop As String) As Boolean
    Select Case prop
        Case "FontName", "DatasheetFontName", "GUID", "NameMap", "EventProcPrefix", "ThemeFontIndex", "PrtMip", _
             "PrtDevMode", "PrtDevNames", "PrtDevModeW", "PrtDevNamesW", "Checksum", "LayoutCachedLeft", "RecSrcDt", _
             "ForeThemeColorIndex", "OldBorderStyle", "ImageData", "PictureData", "ObjectPalette", "WebImagePaddingLeft", "ColumnInfo", "LayoutCachedTop"
            SkipProp = True
    End Select
End Function

Private Function ControlWord(ByVal blockType As String) As String
    Select Case blockType
        Case "TextBox": ControlWord = "Text box"
        Case "Label": ControlWord = "Label"
        Case "CommandButton": ControlWord = "Button"
        Case "ComboBox": ControlWord = "Combo box"
        Case "ListBox": ControlWord = "List box"
        Case "CheckBox": ControlWord = "Check box"
        Case "OptionButton": ControlWord = "Option button"
        Case "OptionGroup": ControlWord = "Option group"
        Case "ToggleButton": ControlWord = "Toggle button"
        Case "Subform": ControlWord = "Subform"
        Case "Tab": ControlWord = "Tab control"
        Case "Page": ControlWord = "Tab page"
        Case "Image": ControlWord = "Image"
        Case "Rectangle": ControlWord = "Rectangle"
        Case "Line": ControlWord = "Line"
        Case "BoundObjectFrame", "UnboundObjectFrame": ControlWord = "Object frame"
        Case "Attachment": ControlWord = "Attachment"
        Case "NavigationControl": ControlWord = "Navigation control"
        Case "NavigationButton": ControlWord = "Navigation button"
        Case "WebBrowser": ControlWord = "Web browser"
        Case "EmptyCell": ControlWord = "Empty cell"
        Case "CustomControl": ControlWord = "ActiveX control"
        Case Else: ControlWord = blockType
    End Select
End Function

' "ControlSource" -> "Control Source", "OnClick" -> "On Click"
Public Function Friendly(ByVal prop As String) As String
    Dim i As Long, c As String, s As String
    For i = 1 To Len(prop)
        c = Mid$(prop, i, 1)
        If i > 1 And c >= "A" And c <= "Z" And StrComp(c, UCase$(c), vbBinaryCompare) = 0 Then
            If StrComp(Mid$(prop, i - 1, 1), LCase$(Mid$(prop, i - 1, 1)), vbBinaryCompare) = 0 Then s = s & " "
        End If
        s = s & c
    Next i
    Friendly = s
End Function

' Removes the surrounding quotes of a SaveAsText string and undoes its escapes (\" is a quote, \\ is a backslash).
Private Function Unquote(ByVal s As String) As String
    Dim i As Long, c As String, out As String
    If Left$(s, 1) = """" Then s = Mid$(s, 2)
    If Right$(s, 1) = """" Then s = Left$(s, Len(s) - 1)
    If InStr(s, "\") = 0 Then Unquote = s: Exit Function
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" And i < Len(s) Then
            i = i + 1
            c = Mid$(s, i, 1)
        End If
        out = out & c
        i = i + 1
    Loop
    Unquote = out
End Function

' ---------------------------------------------------------------------------------------------------------------
' Macros
' ---------------------------------------------------------------------------------------------------------------
Private Sub SearchMacros()
    Dim ao As AccessObject, text As String, lines() As String, i As Long, t As String, eq As Long
    Dim prop As String, value As String, actionNo As Long, actionName As String, whereText As String
    For Each ao In CurrentProject.AllMacros
        If Left$(ao.Name, 1) <> "~" Then
            Progress "macro " & ao.Name
            Meta "M.NAME"
            Check "Macro", ao.Name, "Macro name", ao.Name
            Meta            ' macro actions are reported but have to be changed by hand
            text = ExportText(acMacro, ao.Name, ao.DateModified)
            If Len(text) > 0 Then
                lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
                actionNo = 0
                actionName = ""
                For i = 0 To UBound(lines)
                    t = Trim$(lines(i))
                    eq = InStr(t, " =")
                    If eq > 1 Then
                        prop = Left$(t, eq - 1)
                        value = LTrim$(Mid$(t, eq + 2))
                        If Left$(value, 1) = """" Then
                            value = Unquote(value)
                            If prop = "Action" Then actionNo = actionNo + 1: actionName = value
                            ' "_AXL:" comments repeat the whole macro as XML: skip them
                            If Left$(value, 5) <> "_AXL:" And Left$(LTrim$(value), 1) <> "<" Then
                                If actionNo > 0 Then
                                    whereText = "Action " & actionNo & " (" & actionName & "), " & Friendly(prop)
                                Else
                                    whereText = "Macro, " & Friendly(prop)
                                End If
                                Check "Macro", ao.Name, whereText, value, actionNo
                            End If
                        End If
                    End If
                Next i
            End If
        End If
    Next ao
End Sub

' ---------------------------------------------------------------------------------------------------------------
' VBA code (modules, classes, form and report modules) through the VBE
' ---------------------------------------------------------------------------------------------------------------
Private Sub SearchCode()
    Dim proj As Object, comp As Object, cm As Object, n As Long, i As Long, text As String, lines() As String
    Dim procName As String, kind As Long, whereText As String
    On Error GoTo NoCode
    Set proj = UserProject()
    If proj Is Nothing Then Note "The VBA project could not be read.": Exit Sub
    For Each comp In proj.VBComponents
        Set cm = comp.CodeModule
        n = cm.CountOfLines
        If n > 0 Then
            Progress "code " & comp.Name
            text = cm.lines(1, n)
            If FindIn(text) > 0 Then
                lines = Split(Replace(text, vbCrLf, vbLf), vbLf)
                For i = 0 To UBound(lines)
                    If FindIn(lines(i)) > 0 Then
                        procName = ""
                        On Error Resume Next
                        procName = cm.ProcOfLine(i + 1, kind)
                        On Error GoTo NoCode
                        whereText = "Line " & (i + 1) & IIf(Len(procName) > 0, ", " & procName, ", declarations")
                        Meta "C.LINE"
                        AddResult "Code", comp.Name, whereText, lines(i), FindIn(lines(i)), i + 1, "", comp.Name
                    End If
                Next i
            End If
        End If
    Next comp
    Exit Sub
NoCode:
    Note "VBA code could not be read: " & Err.Description
End Sub

' The VBA project that belongs to the user's database (not the add-in's own project).
Public Function UserProject() As Object
    Dim p As Object, target As String, f As String
    target = CurrentProject.FullName
    For Each p In Application.VBE.VBProjects
        f = ""
        On Error Resume Next
        f = p.FileName
        On Error GoTo 0
        If StrComp(f, target, vbTextCompare) = 0 Then Set UserProject = p: Exit Function
    Next p
End Function

' ---------------------------------------------------------------------------------------------------------------
' Export cache
' ---------------------------------------------------------------------------------------------------------------
Private Function ExportText(ByVal ObjType As AcObjectType, ByVal ObjName As String, ByVal Modified As Date) As String
    Dim file As String, fresh As Boolean
    On Error GoTo Fail
    file = CacheDir() & "\" & Choose(ObjType, "", "F", "R", "M") & "_" & SafeFileName(ObjName) & ".txt"
    If Len(Dir$(file)) > 0 Then
        ' two-second margin: file times and object times are rounded differently
        fresh = (DateDiff("s", Modified, FileDateTime(file)) > 2)
    End If
    If Not fresh Then
        If Len(Dir$(file)) > 0 Then Kill file
        Application.SaveAsText ObjType, ObjName, file
    End If
    ExportText = ReadTextFile(file)
    Exit Function
Fail:
    Note ObjName & " could not be read (" & Err.Description & ")"
    ExportText = ""
End Function

Public Function CacheDir() As String
    Dim base As String, key As String
    If Len(mCacheDir) > 0 Then
        If InStr(mCacheDir, DbKey()) > 0 And Len(Dir$(mCacheDir, vbDirectory)) > 0 Then CacheDir = mCacheDir: Exit Function
    End If
    base = Environ$("TEMP") & "\DeepSearch"
    If Len(Dir$(base, vbDirectory)) = 0 Then MkDir base
    key = base & "\" & DbKey()
    If Len(Dir$(key, vbDirectory)) = 0 Then MkDir key
    mCacheDir = key
    CacheDir = key
End Function

' Short, stable folder name for the current database path.
Private Function DbKey() As String
    Dim s As String, i As Long, h As Double
    s = LCase$(CurrentProject.FullName)
    h = 7
    For i = 1 To Len(s)
        h = h * 31 + AscW(Mid$(s, i, 1))
        h = h - Fix(h / 4294967296#) * 4294967296#
    Next i
    DbKey = SafeFileName(Left$(CurrentProject.Name, 30)) & "_" & Hex$(Fix(h / 65536)) & Hex$(CLng(h - Fix(h / 65536) * 65536#))
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim i As Long, c As String, out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr("\/:*?""<>|. ", c) > 0 Or AscW(c) < 32 Then out = out & "_" Else out = out & c
    Next i
    SafeFileName = out & "_" & Len(s)
End Function

' Reads a text file written by SaveAsText: UTF-16 with a byte order mark, or ANSI.
Private Function ReadTextFile(ByVal file As String) As String
    Dim f As Integer, b() As Byte, n As Long, s As String
    n = FileLen(file)
    If n = 0 Then Exit Function
    f = FreeFile
    Open file For Binary Access Read As #f
    ReDim b(0 To n - 1)
    Get #f, , b
    Close #f
    If n >= 2 Then
        If b(0) = &HFF And b(1) = &HFE Then
            s = b                               ' byte array of UTF-16 text converts straight to a String
            ReadTextFile = Mid$(s, 2)           ' drop the byte order mark
            Exit Function
        End If
    End If
    ReadTextFile = StrConv(b, vbUnicode)
End Function

' Removes this database's cached exports (called by the "refresh" link and the tests).
Public Function dsClearCache() As Boolean
    On Error Resume Next
    Kill CacheDir() & "\*.txt"
    dsClearCache = True
End Function
