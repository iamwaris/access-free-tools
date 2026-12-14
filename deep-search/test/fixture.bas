Option Compare Database
Option Explicit

' Builds the test fixture: a small database with the token planted in known places, plus decoys.
' Loaded into the fixture by run-tests.ps1, run once, then deleted (so this text is not part of what is searched).

Private Function T() As String
    T = "ZQ" & "TOKEN"
End Function

Public Function zzBuildFixture(ByVal MacroFile As String) As String
    On Error GoTo Fail
    MakeTables
    MakeQueries
    MakeForms
    MakeReport
    Application.LoadFromText acMacro, "mcrFix", MacroFile
    MakeModule
    zzBuildFixture = "OK"
    Exit Function
Fail:
    zzBuildFixture = "FAILED: " & Err.Description
End Function

Private Sub SetProp(ByVal Obj As Object, ByVal PropName As String, ByVal PropType As Long, ByVal Value As Variant)
    On Error Resume Next
    Obj.Properties(PropName).Value = Value
    If Err.Number <> 0 Then
        Err.Clear
        Obj.Properties.Append Obj.CreateProperty(PropName, PropType, Value)
    End If
End Sub

Private Sub MakeTables()
    Dim db As DAO.Database, td As DAO.TableDef, f As DAO.Field, rel As DAO.Relation, rf As DAO.Field
    Set db = CurrentDb
    db.Execute "CREATE TABLE tbl" & T() & " (ID AUTOINCREMENT CONSTRAINT pk1 PRIMARY KEY, Label TEXT(50))", dbFailOnError
    db.Execute "CREATE TABLE tblPlain (ID AUTOINCREMENT CONSTRAINT pk2 PRIMARY KEY, Txt TEXT(100), RefID LONG, " & T() & "_Field TEXT(20), Amount CURRENCY)", dbFailOnError
    db.Execute "CREATE TABLE tblOther (ID AUTOINCREMENT CONSTRAINT pk3 PRIMARY KEY, Notes TEXT(100))", dbFailOnError
    db.TableDefs.Refresh
    Set td = db.TableDefs("tblPlain")
    SetProp td, "Description", dbText, "Table about " & T()
    Set f = td.Fields("Txt")
    SetProp f, "Caption", dbText, T() & " caption"
    SetProp f, "Description", dbText, "desc " & T()
    f.DefaultValue = """" & T() & """"
    f.ValidationRule = "<>""x" & "y" & """ Or Is Null"
    f.ValidationRule = "<>""" & T() & """ Or Is Null"
    f.ValidationText = "No " & T() & " allowed"
    Set f = td.Fields("RefID")
    SetProp f, "DisplayControl", dbInteger, 111
    SetProp f, "RowSourceType", dbText, "Table/Query"
    SetProp f, "RowSource", dbText, "SELECT ID FROM tbl" & T()
    ' decoy data: table data must NOT be searched
    db.Execute "INSERT INTO tblOther (Notes) VALUES ('" & T() & " in the data')", dbFailOnError
    Set rel = db.CreateRelation("relFix", "tbl" & T(), "tblPlain")
    Set rf = rel.CreateField("ID")
    rf.ForeignName = "RefID"
    rel.Fields.Append rf
    db.Relations.Append rel
End Sub

Private Sub MakeQueries()
    Dim db As DAO.Database, qd As DAO.QueryDef
    Set db = CurrentDb
    db.CreateQueryDef "qry" & T(), "SELECT ID, '" & T() & "' AS Tag" & vbCrLf & "FROM tblPlain;"
    Set qd = db.CreateQueryDef("qryPlain", "SELECT tblPlain.ID" & vbCrLf & "FROM tblPlain" & vbCrLf & "WHERE tblPlain.Txt='" & T() & "';")
    SetProp qd, "Description", dbText, "about " & T()
    db.CreateQueryDef "qryClean", "SELECT ID FROM tblOther;"
End Sub

Private Function Ctl(ByVal frmName As String, ByVal Kind As AcControlType, ByVal Name As String, ByVal Top As Long, _
                     Optional ByVal Source As String = "", Optional ByVal Section As Long = 0, Optional ByVal IsReport As Boolean = False) As Object
    Dim c As Object
    If IsReport Then
        Set c = Application.CreateReportControl(frmName, Kind, Section, , Source, 300, Top, 3000, 300)
    Else
        Set c = Application.CreateControl(frmName, Kind, Section, , Source, 300, Top, 3000, 300)
    End If
    c.Name = Name
    Set Ctl = c
End Function

Private Sub MakeForms()
    Dim f As Form, n As String, c As Object, longSql As String, i As Long
    Set f = Application.CreateForm()
    n = f.Name
    f.Caption = T() & " form"
    f.RecordSource = "SELECT * FROM tblPlain WHERE Txt='" & T() & "'"
    Set c = Ctl(n, acTextBox, "txtA", 300, "=""" & T() & """ & [Txt]")
    Set c = Ctl(n, acLabel, "lblZ", 700): c.Caption = T() & " label"
    Set c = Ctl(n, acCommandButton, "cmd" & T(), 1100): c.Caption = "Go": c.OnClick = "[Event Procedure]"
    ' a long row source: SaveAsText splits it over several lines and the token sits near the end
    longSql = "SELECT Txt FROM tblPlain WHERE Txt Not In ("
    For i = 1 To 40
        longSql = longSql & "'value" & i & "', "
    Next i
    longSql = longSql & "'" & T() & "') ORDER BY Txt"
    Set c = Ctl(n, acComboBox, "cboA", 1500): c.RowSource = longSql
    Set c = Ctl(n, acTextBox, "txtB", 1900): c.Tag = LCase$(T())             ' lower-case decoy
    Set c = Ctl(n, acTextBox, "txtC", 2300): c.Tag = T() & "X"               ' part-of-word decoy
    Set c = Ctl(n, acTextBox, "txtD", 2700): c.Tag = "nothing here"
    f.HasModule = True
    f.Module.AddFromString "Private Sub cmd" & T() & "_Click()" & vbCrLf & _
                           "    ' comment without it" & vbCrLf & _
                           "    MsgBox ""Clicked " & T() & " button""" & vbCrLf & _
                           "End Sub" & vbCrLf
    DoCmd.Close acForm, n, acSaveYes
    DoCmd.Rename "frmFix", acForm, n

    Set f = Application.CreateForm()
    n = f.Name
    DoCmd.Close acForm, n, acSaveYes
    DoCmd.Rename "frm" & T(), acForm, n

    Set f = Application.CreateForm()
    n = f.Name
    f.Caption = "Clean form"
    Set c = Ctl(n, acLabel, "lblClean", 300): c.Caption = "Nothing to find"
    DoCmd.Close acForm, n, acSaveYes
    DoCmd.Rename "frmClean", acForm, n
End Sub

Private Sub MakeReport()
    Dim r As Report, n As String, c As Object
    Set r = Application.CreateReport()
    n = r.Name
    r.Caption = T() & " report"
    r.RecordSource = "tblPlain"
    Set c = Ctl(n, acTextBox, "txtR", 300, "=[Txt] & "" " & T() & """", acDetail, True)
    DoCmd.Close acReport, n, acSaveYes
    DoCmd.Rename "rptFix", acReport, n
End Sub

Private Sub MakeModule()
    Dim file As String, f As Integer
    file = Environ$("TEMP") & "\ds-fixture-mod.txt"
    f = FreeFile
    Open file For Output As #f
    Print #f, "Option Compare Database"
    Print #f, "Option Explicit"
    Print #f, "Public Const FIX_NAME As String = """ & T() & """"
    Print #f, ""
    Print #f, "Public Function FixFunc() As String"
    Print #f, "    FixFunc = ""value " & T() & " end"""
    Print #f, "    ' lower case: " & LCase$(T())
    Print #f, "    Debug.Print """ & T() & "X"""
    Print #f, "End Function"
    Close #f
    Application.LoadFromText acModule, "modFix", file
    Kill file
End Sub
