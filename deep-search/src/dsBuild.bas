Option Compare Database
Option Explicit

' Build-time only: creates the tables, the registration rows and the two forms. build.ps1 loads this module,
' runs dsBuildAll, then deletes the module, so it does not ship in the add-in.

Private Const FONT As String = "Segoe UI"
Private Const W_MAIN As Long = 14400
Private Const MARGIN As Long = 300

' Event procedures for the form being built. Event expressions such as "=dsDoSearch()" cannot see functions of a
' library database, so each form gets a small code module whose procedures call the functions in dsUI.
Private mCode As String

Private Sub AddCode(ByVal Signature As String, ByVal CallText As String)
    mCode = mCode & "Private Sub " & Signature & vbCrLf & "    " & CallText & vbCrLf & "End Sub" & vbCrLf & vbCrLf
End Sub

Public Function dsBuildAll() As String
    On Error GoTo Fail
    BuildTables
    BuildResultsForm
    BuildSearchForm
    dsBuildAll = "OK"
    Exit Function
Fail:
    dsBuildAll = "FAILED: " & Err.Description
End Function

Private Sub BuildTables()
    Dim db As DAO.Database
    Set db = CurrentDb
    db.Execute "CREATE TABLE dsResult (ID AUTOINCREMENT CONSTRAINT pkResult PRIMARY KEY, Selected YESNO, ObjGroup TEXT(20), ObjName TEXT(255), " & _
               "WhereText TEXT(255), LineNo LONG, CtlName TEXT(255), OpenName TEXT(255), MatchText MEMO, MatchHtml MEMO, " & _
               "Target TEXT(12), PropName TEXT(64), OwnerKind TEXT(12), OwnerName TEXT(255), Status TEXT(255))", dbFailOnError
    db.Execute "CREATE INDEX ixGroup ON dsResult (ObjGroup)", dbFailOnError
    db.Execute "CREATE TABLE USysRegInfo (Subkey TEXT(255), Type LONG, ValName TEXT(255), [Value] TEXT(255))", dbFailOnError
    db.Execute "INSERT INTO USysRegInfo (Subkey, Type) VALUES ('HKEY_CURRENT_ACCESS_PROFILE\Menu Add-Ins\&Deep Search', 0)", dbFailOnError
    db.Execute "INSERT INTO USysRegInfo (Subkey, Type, ValName, [Value]) VALUES ('HKEY_CURRENT_ACCESS_PROFILE\Menu Add-Ins\&Deep Search', 1, 'Expression', '=dsStart()')", dbFailOnError
    db.Execute "INSERT INTO USysRegInfo (Subkey, Type, ValName, [Value]) VALUES ('HKEY_CURRENT_ACCESS_PROFILE\Menu Add-Ins\&Deep Search', 1, 'Library', '|ACCDIR\DeepSearch.accda')", dbFailOnError
    Application.RefreshDatabaseWindow
End Sub

Private Function Ink() As Long: Ink = RGB(20, 33, 50): End Function
Private Function Garnet() As Long: Garnet = RGB(140, 47, 57): End Function
Private Function GarnetDark() As Long: GarnetDark = RGB(107, 35, 43): End Function
Private Function Paper() As Long: Paper = RGB(246, 245, 241): End Function
Private Function PaperAlt() As Long: PaperAlt = RGB(236, 233, 224): End Function
Private Function Slate() As Long: Slate = RGB(85, 96, 111): End Function
Private Function LineClr() As Long: LineClr = RGB(220, 216, 205): End Function

Private Function NewForm(ByRef tempName As String) As Form
    Dim f As Form
    Set f = Application.CreateForm()
    tempName = f.Name
    f.RecordSelectors = False
    f.NavigationButtons = False
    f.DividingLines = False
    f.AutoCenter = True
    f.AllowLayoutView = False
    f.ShortcutMenu = False
    f.ControlBox = True
    f.MinMaxButtons = 0
    Set NewForm = f
End Function

Private Sub SaveAs(ByVal tempName As String, ByVal finalName As String)
    Dim md As Module
    Forms(tempName).HasModule = True
    Set md = Forms(tempName).Module
    If InStr(1, md.Lines(1, md.CountOfLines), "Option Explicit", vbTextCompare) = 0 Then md.InsertLines md.CountOfLines + 1, "Option Explicit"
    md.InsertLines md.CountOfLines + 1, vbCrLf & mCode
    mCode = ""
    DoCmd.Close acForm, tempName, acSaveYes
    DoCmd.Rename finalName, acForm, tempName
End Sub

Private Function Lbl(ByVal frmName As String, ByVal Name As String, ByVal Caption As String, ByVal l As Long, ByVal t As Long, _
                     ByVal w As Long, ByVal h As Long, Optional ByVal Size As Long = 10, Optional ByVal Bold As Boolean = False, _
                     Optional ByVal Color As Long = -1) As Control
    Dim c As Control
    Set c = Application.CreateControl(frmName, acLabel, acDetail, , , l, t, w, h)
    c.Name = Name
    c.Caption = IIf(Len(Caption) = 0, " ", Caption)
    c.FontName = FONT
    c.FontSize = Size
    c.FontBold = Bold
    c.ForeColor = IIf(Color = -1, Ink(), Color)
    c.BackStyle = 0
    c.BorderStyle = 0
    Set Lbl = c
End Function

' Style: 0 = quiet (grey), 1 = primary (filled garnet), 2 = outline garnet (for the action that changes things)
Private Function Btn(ByVal frmName As String, ByVal Name As String, ByVal Caption As String, ByVal l As Long, ByVal t As Long, _
                     ByVal w As Long, ByVal h As Long, ByVal Handler As String, Optional ByVal Style As Long = 0, _
                     Optional ByVal Tip As String = "") As Control
    Dim c As Control
    Set c = Application.CreateControl(frmName, acCommandButton, acDetail, , , l, t, w, h)
    c.Name = Name
    c.Caption = Caption
    c.OnClick = "[Event Procedure]"
    AddCode Name & "_Click()", Handler
    c.FontName = FONT
    c.FontSize = IIf(Style = 1, 11, 10)
    c.FontBold = (Style > 0)
    c.UseTheme = True                      ' button colours only apply when Use Theme is on
    c.BackStyle = 1
    c.Gradient = 0
    c.BorderStyle = 1
    FlatLook c
    Select Case Style
        Case 1
            c.BackColor = Garnet(): c.BorderColor = Garnet(): c.ForeColor = vbWhite
            c.HoverColor = GarnetDark(): c.HoverForeColor = vbWhite
            c.PressedColor = GarnetDark(): c.PressedForeColor = vbWhite
        Case 2
            c.BackColor = vbWhite: c.BorderColor = Garnet(): c.ForeColor = Garnet()
            c.HoverColor = Garnet(): c.HoverForeColor = vbWhite
            c.PressedColor = GarnetDark(): c.PressedForeColor = vbWhite
        Case Else
            c.BackColor = PaperAlt(): c.BorderColor = LineClr(): c.ForeColor = Ink()
            c.HoverColor = vbWhite: c.HoverForeColor = Garnet()
            c.PressedColor = LineClr(): c.PressedForeColor = Ink()
    End Select
    If Len(Tip) > 0 Then c.ControlTipText = Tip
    Set Btn = c
End Function

' Removes the theme's bevel, glow and shadow so the button is a plain flat rectangle.
Private Sub FlatLook(ByVal c As Control)
    On Error Resume Next
    c.Shape = 0
    c.Bevel = 0
    c.Glow = 0
    c.Shadow = 0
    c.SoftEdges = 0
    c.BorderWidth = 1
End Sub

Private Sub Anchor(ByVal c As Control, ByVal Horizontal As Long, Optional ByVal Vertical As Long = 0)
    c.HorizontalAnchor = Horizontal        ' 0 left, 1 right, 2 stretch
    c.VerticalAnchor = Vertical            ' 0 top, 1 bottom, 2 stretch
End Sub

Private Sub Chk(ByVal frmName As String, ByVal Name As String, ByVal Caption As String, ByVal l As Long, ByVal t As Long, _
                ByVal DefaultOn As Boolean, ByVal Tip As String)
    Dim c As Control, lb As Control
    Set c = Application.CreateControl(frmName, acCheckBox, acDetail, , , l, t + 45, 260, 240)
    c.Name = Name
    c.DefaultValue = IIf(DefaultOn, "True", "False")
    c.ControlTipText = Tip
    Set lb = Application.CreateControl(frmName, acLabel, acDetail, Name, , l + 300, t, Len(Caption) * 115 + 150, 300)
    lb.Name = "lbl" & Mid$(Name, 4)
    lb.Caption = Caption
    lb.FontName = FONT
    lb.FontSize = 10
    lb.ForeColor = Ink()
    lb.BackStyle = 0
End Sub

' ---------------------------------------------------------------------------------------------------------------
' Results list (continuous form). Column positions are shared with the headings on the main form.
'   tick 110 | type 480 | object 1560 | where 4120 | text 7500 | Open 12680
Private Sub BuildResultsForm()
    Dim f As Form, n As String, c As Control, g As Variant, clr As Variant, i As Long, fc As FormatCondition
    Dim rowH As Long
    rowH = 400
    Set f = NewForm(n)
    f.RecordSource = "SELECT * FROM dsResult ORDER BY ID"
    f.DefaultView = 1                      ' continuous forms
    f.ScrollBars = 2                       ' vertical only
    f.AllowAdditions = False
    f.AllowDeletions = False
    f.AllowEdits = True                    ' only the tick box can be changed: every other control is locked
    f.Width = 13560
    f.Section(acDetail).Height = rowH
    f.Section(acDetail).BackColor = vbWhite
    f.Section(acDetail).AlternateBackColor = Paper()
    f.Section(acDetail).OnDblClick = "[Event Procedure]"
    AddCode f.Section(acDetail).Name & "_DblClick(Cancel As Integer)", "dsOpenCurrent"

    Set c = Application.CreateControl(n, acCheckBox, acDetail, , "Selected", 110, 80, 260, 240)
    c.Name = "chkSel"
    c.ControlTipText = "Ticked rows are changed when you press Replace ticked"
    c.BeforeUpdate = "[Event Procedure]"
    AddCode "chkSel_BeforeUpdate(Cancel As Integer)", "Cancel = dsTickGuard()"

    Set c = ResultBox(n, "txtType", "ObjGroup", 480, 60, 1000, rowH - 120)
    c.TextAlign = 2
    c.FontBold = True
    c.FontSize = 9
    c.ForeColor = vbWhite
    c.BackStyle = 1
    c.BackColor = Slate()
    g = Array("Table", "Query", "Form", "Report", "Macro", "Code")
    clr = Array(RGB(47, 84, 130), RGB(60, 122, 93), RGB(140, 47, 57), RGB(160, 105, 20), RGB(110, 80, 140), RGB(70, 78, 90))
    For i = 0 To 5
        Set fc = c.FormatConditions.Add(acFieldValue, acEqual, """" & g(i) & """")
        fc.BackColor = clr(i)
        fc.ForeColor = vbWhite
        fc.FontBold = True
    Next i

    Set c = ResultBox(n, "txtObj", "ObjName", 1560, 50, 2500, rowH - 100)
    c.FontBold = True
    Set c = ResultBox(n, "txtWhere", "WhereText", 4120, 50, 3320, rowH - 100)
    c.ForeColor = Slate()
    Set c = ResultBox(n, "txtHtml", "MatchHtml", 7500, 50, 5100, rowH - 100)
    c.TextFormat = 1                       ' rich text, so the match can be shown in colour
    c.FontName = "Consolas"
    Anchor c, 2

    Set c = Btn(n, "cmdRowOpen", "Open", 12680, 50, 760, rowH - 100, "dsOpenCurrent", 0, "Open this object in design view")
    c.FontSize = 9
    Anchor c, 1

    SaveAs n, "dsResults"
End Sub

Private Function ResultBox(ByVal frmName As String, ByVal Name As String, ByVal Source As String, ByVal l As Long, ByVal t As Long, _
                           ByVal w As Long, ByVal h As Long) As Control
    Dim c As Control
    Set c = Application.CreateControl(frmName, acTextBox, acDetail, , Source, l, t, w, h)
    c.Name = Name
    c.FontName = FONT
    c.FontSize = 10
    c.ForeColor = Ink()
    c.BackStyle = 0
    c.BorderStyle = 0
    c.Locked = True
    c.TabStop = False
    c.OnDblClick = "[Event Procedure]"
    AddCode Name & "_DblClick(Cancel As Integer)", "dsOpenCurrent"
    Set ResultBox = c
End Function

' ---------------------------------------------------------------------------------------------------------------
Private Sub BuildSearchForm()
    Dim f As Form, n As String, c As Control, x As Long, y As Long, g As Variant
    Dim colW As Long
    Set f = NewForm(n)
    f.Caption = "Deep Search"
    f.ScrollBars = 0
    f.Width = W_MAIN
    f.Section(acDetail).Height = 9300
    f.Section(acDetail).BackColor = Paper()
    f.OnLoad = "[Event Procedure]"
    AddCode "Form_Load()", "dsFormLoad"

    ' Header band
    Set c = Application.CreateControl(n, acRectangle, acDetail, , , 0, 0, W_MAIN, 1050)
    c.Name = "boxHeader": c.BackStyle = 1: c.BackColor = Ink(): c.BorderStyle = 0
    Anchor c, 2
    Lbl n, "lblTitle", "Deep Search", MARGIN, 150, 6000, 480, 18, True, vbWhite
    Lbl n, "lblSub", "Find a word anywhere in this database, and replace it if you want to.", MARGIN, 620, 11000, 320, 10, False, RGB(201, 210, 222)

    ' Step 1: search
    y = 1200
    Lbl n, "lblTerm", "1.  Search for", MARGIN, y, 3000, 300, 10, True
    Set c = Application.CreateControl(n, acTextBox, acDetail, , , MARGIN, y + 310, 10900, 500)
    c.Name = "txtTerm": c.FontName = FONT: c.FontSize = 14: c.ForeColor = Ink()
    c.BorderColor = RGB(51, 70, 95): c.BackColor = vbWhite
    c.LeftMargin = 120: c.TopMargin = 50
    c.ControlTipText = "For example a field name, a table name or a word from a message"
    Anchor c, 2
    Set c = Btn(n, "cmdSearch", "Search", MARGIN + 11050, y + 310, W_MAIN - 2 * MARGIN - 11050, 500, "dsDoSearch", 1, "Search (Enter)")
    c.Default = True
    Anchor c, 1

    ' Look-in row
    y = 2130
    Lbl n, "lblLook", "Look in", MARGIN, y, 900, 300, 10, False, Slate()
    x = MARGIN + 1000
    For Each g In Array("Tables", "Queries", "Forms", "Reports", "Macros", "Code")
        Chk n, "chk" & g, IIf(g = "Code", "Code (VBA)", CStr(g)), x, y, True, "Search in " & LCase$(CStr(g))
        x = x + IIf(g = "Code", 1700, IIf(g = "Queries" Or g = "Reports", 1450, 1300))
    Next g
    x = x + 250
    Set c = Application.CreateControl(n, acLine, acDetail, , , x - 200, y, 0, 300)
    c.Name = "linOpt": c.BorderColor = LineClr()
    Chk n, "chkCase", "Match case", x, y, False, "ORDER and Order are treated as different words"
    Chk n, "chkWhole", "Whole word only", x + 1650, y, False, "Finds Qty but not QtyOrdered"

    ' Step 2: replace (optional)
    y = 2620
    Lbl n, "lblReplace", "2.  Replace with (optional)", MARGIN, y, 4000, 300, 10, True
    Set c = Application.CreateControl(n, acTextBox, acDetail, , , MARGIN, y + 310, 8300, 420)
    c.Name = "txtReplace": c.FontName = FONT: c.FontSize = 12: c.ForeColor = Ink()
    c.BorderColor = LineClr(): c.BackColor = vbWhite
    c.LeftMargin = 120: c.TopMargin = 40
    c.ControlTipText = "The new text. Only ticked rows are changed, and a backup copy is saved first."
    Anchor c, 2
    Set c = Btn(n, "cmdReplace", "Replace ticked...", MARGIN + 8450, y + 310, 2450, 420, "dsDoReplace", 2, "Change the ticked rows. A backup copy of the database is saved first.")
    Anchor c, 1
    Set c = Lbl(n, "lblSafe", "A backup copy is saved first.", MARGIN + 11050, y + 370, W_MAIN - 2 * MARGIN - 11050, 300, 9, False, Slate())
    Anchor c, 1

    ' Filter chips
    y = 3560
    x = MARGIN
    Set c = Btn(n, "cmdChipAll", "All  0", x, y, 1500, 400, "dsFilter ""All""", 0, "Show every match")
    x = x + 1580
    For Each g In Array("Table", "Query", "Form", "Report", "Macro", "Code")
        Set c = Btn(n, "cmdChip" & g, CStr(g), x, y, 1900, 400, "dsFilter """ & g & """", 0, "Show only matches in this group")
        x = x + 1980
    Next g

    ' Status line
    Set c = Lbl(n, "lblStatus", "", MARGIN, 4080, W_MAIN - 2 * MARGIN, 320, 10, False, Slate())
    Anchor c, 2

    ' Column headings + results
    y = 4500
    colW = W_MAIN - 2 * MARGIN
    Set c = Application.CreateControl(n, acRectangle, acDetail, , , MARGIN, y, colW, 340)
    c.Name = "boxCols": c.BackStyle = 1: c.BackColor = Ink(): c.BorderStyle = 0
    Anchor c, 2
    Lbl n, "lblColType", "TYPE", MARGIN + 540, y + 50, 900, 260, 8, True, RGB(228, 233, 240)
    Lbl n, "lblColObj", "OBJECT", MARGIN + 1560, y + 50, 2000, 260, 8, True, RGB(228, 233, 240)
    Lbl n, "lblColWhere", "WHERE", MARGIN + 4120, y + 50, 2000, 260, 8, True, RGB(228, 233, 240)
    Lbl n, "lblColText", "TEXT (MATCH IN RED)", MARGIN + 7500, y + 50, 3000, 260, 8, True, RGB(228, 233, 240)
    Set c = Application.CreateControl(n, acSubform, acDetail, , , MARGIN, y + 340, colW, 3700)
    c.Name = "sfr"
    c.SourceObject = "dsResults"
    c.BorderColor = LineClr()
    c.TabStop = False
    Anchor c, 2, 2

    ' Footer
    y = 8720
    Anchor Btn(n, "cmdTickAll", "Tick all", MARGIN, y, 1250, 400, "dsTick True", 0, "Tick every row that can be replaced"), 0, 1
    Anchor Btn(n, "cmdTickNone", "Untick all", MARGIN + 1330, y, 1350, 400, "dsTick False", 0, "Untick every row"), 0, 1
    Anchor Btn(n, "cmdOpen", "Open selected", MARGIN + 3000, y, 1800, 400, "dsOpenCurrent", 0, "Open the selected result in design view"), 0, 1
    Anchor Btn(n, "cmdExport", "Save list (CSV)", MARGIN + 4880, y, 1850, 400, "dsExportCsv", 0, "Save the list as a file that opens in Excel"), 0, 1
    Anchor Btn(n, "cmdHelp", "How it works", MARGIN + 6810, y, 1650, 400, "dsHelp", 0, "What is searched, what can be replaced, and how to undo"), 0, 1
    Set c = Lbl(n, "lblFoot", "Deep Search " & DS_VERSION & "  |  free from msaccessexpert.com", W_MAIN - MARGIN - 5000, y + 60, 5000, 300, 9, False, Slate())
    c.TextAlign = 3
    Anchor c, 1, 1

    f.Section(acDetail).Height = 9300
    SaveAs n, "dsSearch"
End Sub
