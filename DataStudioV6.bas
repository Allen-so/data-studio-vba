Attribute VB_Name = "DataStudioV6R3"
Option Explicit
Private lang As Boolean, dataOK As Boolean, currentView As String
Private Const COL_BG As Long = 16382457
Private Const COL_WHITE As Long = 16777215
Private Const COL_INK As Long = 3352613
Private Const COL_SUB As Long = 8879223
Private Const COL_LINE As Long = 15722473
Private Const COL_BLUE As Long = 15298304
Private Const COL_BLUE_LIGHT As Long = 16774122
Private Const COL_GREEN As Long = 4879141
Private Const COL_GREEN_LIGHT As Long = 15660520
Private Const COL_SIDE As Long = 16052719
Private Const COL_RED As Long = 4539860
Private Const META As String = "Data Catalog"
Private Const CONFIG As String = "Data Settings"
Private Const MAXROWS As Long = 50000
Private Const MAXCOLS As Long = 128
Private Const PAGE_SIZE As Long = 8
Private Const MAXSETS As Long = 30
Private data() As Variant, fields() As String, types() As String, inferred() As String
Private validCounts() As Long, missingCounts() As Long
Private nr As Long, nc As Long, matched As Long, activeSet As Long
Private groupCol As Long, metricCol As Long, metricOp As String
Private selectionType As String, page As Long
Private filterCol As Long, filterValue As String, filterLo As Double, filterHi As Double
Private selectionLabels() As String, selectionIds() As Long, selectionN As Long
Private dateTarget As String, calendarAt As Date
Private dateMin As Date, dateMax As Date, chosenStart As Date, chosenEnd As Date
Private minNum As Double, maxNum As Double
Private testMode As Boolean, testLog As Worksheet, testN As Long, testFail As Long


Private filterEnabled() As Boolean, filterText() As String
Private filterMinimum() As Double, filterMaximum() As Double
Private numberMin As Double, numberMax As Double
Private totalValue As Double, meanValue As Double
Private resultGroups As Long
Private confirmed As Boolean
Private dateCol6 As Long,category6 As Long,gField6 As Long,tField6 As Long,gN6 As Long,tN6 As Long,valN6 As Long,detailCol6 As Long
Private sum6 As Double,min6 As Double,max6 As Double
Private gNames6() As String,tNames6() As String,gValues6() As Double,tValues6() As Double,gCounts6() As Long,tCounts6() As Long
Private detailKey6 As String,hist6 As Boolean
Private Function Z(ByVal hexText As String) As String
    Dim bits As Variant, k As Variant
    If Len(hexText) = 0 Then Exit Function
    bits = Split(hexText, " ")
    For Each k In bits
        If Len(k) Then Z = Z & ChrW(CLng("&H" & k))
    Next k
End Function

Private Function T(ByVal en As String, ByVal zh As String) As String
    If lang Then T = Z(zh) Else T = en
End Function

Private Function WS(ByVal nm As String) As Worksheet
    Set WS = ThisWorkbook.Worksheets(nm)
End Function

Private Function EnsureSheet(ByVal nm As String) As Worksheet
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then
            Set EnsureSheet = w
            Exit Function
        End If
    Next w
    ThisWorkbook.Activate
    Set w = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Start"))
    w.Name = nm
    Set EnsureSheet = w
End Function

Private Function Exists(ByVal nm As String) As Boolean
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then Exists = True: Exit Function
    Next w
End Function

Private Function OwnMacro(ByVal macroName As String) As String
    OwnMacro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macroName
End Function

Public Function StudioUIFont(ByVal chinese As Boolean) As String
    If chinese Then
#If Mac Then
        StudioUIFont = "Heiti TC"
#Else
        StudioUIFont = "Microsoft JhengHei"
#End If
    Else
        StudioUIFont = "Arial"
    End If
End Function

Private Function SShape(ByVal nm As String, ByVal x As Double, ByVal y As Double, ByVal wid As Double, ByVal hei As Double, ByVal color As Long, Optional ByVal roundness As Boolean = False, Optional ByVal border As Long = -1) As Shape
    Dim sh As Shape
    Set sh = WS("Studio").Shapes.AddShape(IIf(roundness, msoShapeRoundedRectangle, msoShapeRectangle), x, y, wid, hei)
    sh.Name = nm
    sh.Fill.Solid: sh.Fill.ForeColor.RGB = color
    If border < 0 Then
        sh.Line.Visible = msoFalse
    Else
        sh.Line.Visible = msoTrue: sh.Line.ForeColor.RGB = border: sh.Line.Weight = 0.65
    End If
    If roundness Then
        On Error Resume Next
        sh.Adjustments.Item(1) = WorksheetFunction.Min(0.12, 10 / WorksheetFunction.Min(wid, hei))
        On Error GoTo 0
    End If
    sh.Placement = xlFreeFloating
    Set SShape = sh
End Function

Private Sub Panel(ByVal nm As String, ByVal x As Double, ByVal y As Double, ByVal wid As Double, ByVal hei As Double, Optional ByVal color As Long = COL_WHITE)
    Dim sh As Shape
    Set sh = SShape(nm, x, y, wid, hei, color, True, COL_LINE)
End Sub

Private Sub TextAt(ByVal nm As String, ByVal txt As String, ByVal x As Double, ByVal y As Double, ByVal wid As Double, ByVal hei As Double, ByVal size As Double, ByVal color As Long, Optional ByVal bold As Boolean = False)
    Dim sh As Shape
    Set sh = WS("Studio").Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, wid, hei)
    sh.Name = nm
    sh.Line.Visible = msoFalse: sh.Fill.Visible = msoFalse
    With sh.TextFrame2
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse: .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        With .TextRange.Font
            .Name = StudioUIFont(lang): .Size = size: .Bold = IIf(bold, msoTrue, msoFalse): .Fill.ForeColor.RGB = color
        End With
    End With
    On Error Resume Next
    If lang Then
        CallByName sh.TextFrame2.TextRange.Font, "NameFarEast", VbLet, StudioUIFont(True)
        sh.TextFrame.Characters.Font.Name = StudioUIFont(True)
    End If
    On Error GoTo 0
    sh.Placement = xlFreeFloating
End Sub

Private Sub Btn(ByVal nm As String, ByVal txt As String, ByVal x As Double, ByVal y As Double, ByVal wid As Double, ByVal hei As Double, ByVal macro As String, Optional ByVal primary As Boolean = False, Optional ByVal selected As Boolean = False)
    Dim sh As Shape, fill As Long, color As Long
    fill = COL_WHITE: color = COL_INK
    If selected Then fill = COL_BLUE_LIGHT: color = COL_BLUE
    If primary Then fill = COL_BLUE: color = COL_WHITE
    Set sh = SShape(nm, x, y, wid, hei, fill, True, IIf(primary, -1, COL_LINE))
    With sh.TextFrame2
        .MarginLeft = 8: .MarginRight = 8: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse: .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        With .TextRange.Font
            .Name = StudioUIFont(lang): .Size = 10.5: .Bold = msoTrue: .Fill.ForeColor.RGB = color
        End With
    End With
    On Error Resume Next
    If lang Then
        CallByName sh.TextFrame2.TextRange.Font, "NameFarEast", VbLet, StudioUIFont(True)
        sh.TextFrame.Characters.Font.Name = StudioUIFont(True)
    End If
    On Error GoTo 0
    If Len(macro) Then
        sh.OnAction = OwnMacro(macro)
    Else
        sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(174, 181, 190)
    End If
End Sub

Private Sub CleanSurface()
    Dim w As Worksheet, i As Long
    Set w = WS("Studio"): w.Visible = xlSheetVisible: w.Activate
    HideInternal
    For i = w.Shapes.Count To 1 Step -1: w.Shapes(i).Delete: Next i
    w.Cells.Clear
    w.Range("A1:AZ60").Interior.Color = COL_BG
    w.Columns("A:AZ").ColumnWidth = 10
    ActiveWindow.DisplayGridlines = False: ActiveWindow.DisplayHeadings = False: ActiveWindow.Zoom = 90
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    w.Range("AZ1").Select: ActiveWindow.ScrollColumn = 1: ActiveWindow.ScrollRow = 1
End Sub

Private Sub Nav(ByVal nm As String, ByVal label As String, ByVal y As Double, ByVal macro As String, ByVal active As Boolean)
    Dim sh As Shape
    Set sh = SShape("Nav" & nm, 14, y, 159, 33, IIf(active, COL_BLUE_LIGHT, COL_SIDE), True)
    With sh.TextFrame2
        .MarginLeft = 11: .MarginRight = 4: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle: .WordWrap = msoFalse
        .TextRange.Text = label: .TextRange.ParagraphFormat.Alignment = msoAlignLeft
        .TextRange.Font.Name = StudioUIFont(lang): .TextRange.Font.Size = 11.5
        .TextRange.Font.Fill.ForeColor.RGB = IIf(active, COL_BLUE, COL_SUB)
        .TextRange.Font.Bold = IIf(active, msoTrue, msoFalse)
    End With
    On Error Resume Next
    If lang Then
        CallByName sh.TextFrame2.TextRange.Font, "NameFarEast", VbLet, StudioUIFont(True)
        sh.TextFrame.Characters.Font.Name = StudioUIFont(True)
    End If
    On Error GoTo 0
    If Not dataOK And (nm = "Fields" Or nm = "Filters" Or nm = "Report" Or nm = "Data") Then
        sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(174, 181, 190)
        sh.OnAction = ""
    Else
        sh.OnAction = OwnMacro(macro)
    End If
End Sub

Private Sub Kpi(ByVal nm As String, ByVal label As String, ByVal value As String, ByVal mini As String, ByVal x As Double, ByVal y As Double)
    Panel nm & "Panel", x, y, 212, 100
    TextAt nm & "Label", label, x + 15, y + 11, 184, 18, 11, COL_SUB, True
    TextAt nm & "Val", value, x + 15, y + 31, 188, 35, 24, COL_INK, True
    TextAt nm & "Mini", mini, x + 15, y + 73, 188, 15, 10, COL_SUB
End Sub

Private Function EmptyValue(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then EmptyValue = True: Exit Function
    EmptyValue = Len(Trim$(CStr(v))) = 0
End Function
Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then CellText = "#ERROR": Exit Function
    If EmptyValue(v) Then CellText = "(Blank)" Else CellText = CStr(v)
End Function
Private Function NumericValue(ByVal v As Variant, ByRef x As Double) As Boolean
    If EmptyValue(v) Or VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) Then
        On Error Resume Next
        x = CDbl(v): NumericValue = (Err.Number = 0)
        On Error GoTo 0
    End If
End Function
Private Function DateNumber(ByVal v As Variant, ByRef x As Double, Optional ByVal allowNumber As Boolean = False) As Boolean
    Dim ss As String, yr As Long, mo As Long, dy As Long, dt As Date
    If EmptyValue(v) Then Exit Function
    On Error GoTo noDate
    If VarType(v) = vbDate Then
        x = Fix(CDbl(v)): DateNumber = True: Exit Function
    End If
    If IsNumeric(v) Then
        If allowNumber And CDbl(v) >= 1 And CDbl(v) <= 2958465 Then x = Fix(CDbl(v)): DateNumber = True
        Exit Function
    End If
    ss = Trim$(CStr(v))
    If Len(ss) >= 10 And Mid$(ss, 5, 1) = "-" And Mid$(ss, 8, 1) = "-" Then
        yr = CLng(Left$(ss, 4)): mo = CLng(Mid$(ss, 6, 2)): dy = CLng(Mid$(ss, 9, 2))
        dt = DateSerial(yr, mo, dy)
        If Year(dt) <> yr Or Month(dt) <> mo Or Day(dt) <> dy Then Exit Function
        x = CDbl(dt): DateNumber = True: Exit Function
    End If
    If Len(ss) >= 6 And (InStr(ss, "/") > 0 Or InStr(ss, "-") > 0) And IsDate(ss) Then
        x = Fix(CDbl(CDate(ss))): DateNumber = True
    End If
noDate:
End Function
Private Function IdentifierName(ByVal name As String) As Boolean
    Dim n As String
    n = LCase$(Trim$(name))
    IdentifierName = (n = "id" Or n="order number" Or n="invoice number" Or n="customer number" Or n="employee number" Or n="student number" Or n="account number" Or InStr(n,Z("55AE 865F"))>0 Or InStr(n,Z("96FB 8A71"))>0 Or InStr(n,Z("90F5 7DE8"))>0 Or Right$(n, 3) = " id" Or Right$(n, 3) = "_id" Or InStr(n, "sku") > 0 Or InStr(n, "code") > 0 Or InStr(n, "phone") > 0 Or InStr(n, "postal") > 0 Or InStr(n, Z("7DE8 865F")) > 0)
End Function
Private Function SetCount() As Long
    SetCount = CLng(Val(WS(META).Range("B1").Value2))
End Function
Private Function SheetName(ByVal i As Long) As String
    SheetName = "DS Raw " & Format$(i, "00")
End Function
Private Sub HideInternal()
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If w.Name <> "Start" And w.Name <> "Studio" Then
            If w.Name = "Filtered Data" Or w.Name = "Report Data" Then w.Visible = xlSheetHidden Else w.Visible = xlSheetVeryHidden
        End If
    Next w
End Sub
Private Sub EnsureStructure()
    Dim w As Worksheet
    Set w = EnsureSheet(META)
    If Len(CStr(w.Range("A1").Value2)) = 0 Then
        w.Range("A1").Value2 = "Dataset count": w.Range("B1").Value2 = 0
        w.Range("A3:F3").Value = Array("ID", "File", "Worksheet", "Header row", "Rows", "Columns")
    End If
    Set w = EnsureSheet(CONFIG)
    If Len(CStr(w.Range("B1").Value2)) = 0 Then
        w.Range("A1:A4").Value = Application.Transpose(Array("Language", "Active dataset", "Group", "Metric"))
        w.Range("B1").Value2 = "EN": w.Range("B2").Value2 = 0
    End If
    Set w = EnsureSheet("Filtered Data"): Set w = EnsureSheet("Report Data")
End Sub
Private Function SourceBounds(ByVal sh As Worksheet, ByRef lastR As Long, ByRef lastC As Long) As Boolean
    Dim hit As Range
    On Error Resume Next
    Set hit = sh.Cells.Find(What:="*", After:=sh.Cells(1, 1), LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not hit Is Nothing Then lastR = hit.Row
    Set hit = Nothing
    Set hit = sh.Cells.Find(What:="*", After:=sh.Cells(1, 1), LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If Not hit Is Nothing Then lastC = hit.Column
    On Error GoTo 0
    SourceBounds = lastR >= 2 And lastC >= 1
End Function
Private Function GuessHeader(ByRef arr As Variant) As Long
    Dim r As Long, c As Long, m As Long, n As Long, tx As Long, filled As Long, below As Long, score As Double, best As Double, v As Variant
    m = UBound(arr, 1): n = UBound(arr, 2): best = -1E+20
    For r = 1 To WorksheetFunction.Min(25, m - 1)
        tx = 0: filled = 0: below = 0
        For c = 1 To n
            v = arr(r, c)
            If Not EmptyValue(v) Then
                filled = filled + 1
                If VarType(v) = vbString And Not IsNumeric(v) Then tx = tx + 1
            End If
            If Not EmptyValue(arr(r + 1, c)) Then below = below + 1
        Next c
        score = tx * 4 + filled * 2 + below - (n - filled) - r * 0.1
        If filled >= 1 And below >= 1 And score > best Then GuessHeader = r: best = score
    Next r
    If GuessHeader = 0 Then GuessHeader = 1
End Function
Private Function CaptureTable(ByVal sh As Worksheet, ByVal filename As String, ByVal id As Long) As Boolean
    Dim r As Long, c As Long, h As Long, raw As Variant, target As Worksheet, rr As Long, cc As Long, f As String, v As Variant
    If Not SourceBounds(sh, r, c) Then Exit Function
    If r > MAXROWS Or c > MAXCOLS Then Err.Raise 611, , sh.Name & ": dataset exceeds 50,000 rows or 128 columns."
    raw = sh.Range(sh.Cells(1, 1), sh.Cells(r, c)).Value2
    If Not IsArray(raw) Then Exit Function
    h = GuessHeader(raw)
    Set target = EnsureSheet(SheetName(id))
    target.Cells.Clear
    ' Preserve source date formatting and text identifiers; no formulas are copied.
    For cc = 1 To c
        For rr = h + 1 To WorksheetFunction.Min(r, h + 100)
            v = sh.Cells(rr, cc).Value
            If Not EmptyValue(v) Then
                If VarType(v) = vbDate Then
                    target.Columns(cc).NumberFormat = "yyyy-mm-dd"
                    If sh.Parent.Date1904 And Not ThisWorkbook.Date1904 Then
                        Dim adjRow As Long
                        For adjRow=h+1 To r
                            If IsNumeric(raw(adjRow,cc)) And Not EmptyValue(raw(adjRow,cc)) Then raw(adjRow,cc)=CDbl(raw(adjRow,cc))+1462
                        Next adjRow
                    End If
                    Exit For
                ElseIf VarType(v) = vbString Then
                    If IsNumeric(v) Then target.Columns(cc).NumberFormat = "@"
                End If
            End If
        Next rr
    Next cc
    For rr = 1 To r
        For cc = 1 To c
            If VarType(raw(rr, cc)) = vbString Then
                If Len(CStr(raw(rr, cc))) > 0 Then
                    If Left$(CStr(raw(rr, cc)), 1) = "=" Then raw(rr, cc) = "'" & CStr(raw(rr, cc))
                End If
            End If
        Next cc
    Next rr
    target.Range("A1").Resize(r, c).Value2 = raw
    WS(META).Cells(id + 3, 1).Resize(1, 6).Value = Array(id, filename, sh.Name, h, r, c)
    target.Visible = xlSheetVeryHidden
    CaptureTable = True
End Function
Private Sub ResetFilterState()
    filterCol = 0: filterValue = "": filterLo = 0: filterHi = 0: chosenStart = 0: chosenEnd = 0
    groupCol = 0: metricCol = 0: metricOp = "Count"
End Sub
Private Sub ImportBook(ByVal path As String)
    Dim ext As Workbook, w As Workbook, sh As Worksheet, sec As Long, openedNew As Boolean
    Dim oldN As Long, n As Long, i As Long, originalErr As String
    If StrComp(path, ThisWorkbook.FullName, vbTextCompare) = 0 Then Err.Raise 612, , "Choose a data file, not Data Studio."
    oldN = SetCount(): n = oldN
    On Error GoTo failed
    sec = Application.AutomationSecurity: Application.AutomationSecurity = msoAutomationSecurityForceDisable
    For Each w In Application.Workbooks
        If StrComp(w.FullName, path, vbTextCompare) = 0 Then Set ext = w: Exit For
    Next w
    If ext Is Nothing Then
        Set ext = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        openedNew = True
    End If
    For Each sh In ext.Worksheets
        If n >= MAXSETS Then Err.Raise 613, , "At most 30 datasets per workspace."
        If CaptureTable(sh, ext.Name, n + 1) Then n = n + 1
    Next sh
    If openedNew Then ext.Close False
    openedNew = False
    Application.AutomationSecurity = sec
    If n = oldN Then Err.Raise 614, , "No tabular data found."
    WS(META).Range("B1").Value2 = n
    activeSet = oldN + 1
    WS(CONFIG).Range("B2").Value2 = activeSet
    Application.Calculate: DoEvents
    ResetFilterState
    LoadActive
    Exit Sub
failed:
    originalErr = Err.Description
    On Error Resume Next
    If openedNew Then ext.Close False
    Application.AutomationSecurity = sec
    For i = oldN + 1 To n + 1
        If Exists(SheetName(i)) Then WS(SheetName(i)).Cells.Clear
        WS(META).Rows(i + 3).ClearContents
    Next i
    WS(META).Range("B1").Value2 = oldN
    On Error GoTo 0
    Err.Raise 615, , originalErr
End Sub
Private Sub LoadActive()
    Dim cfg As Worksheet, raw As Variant, w As Worksheet, h As Long, rr As Long, cc As Long, r As Long, c As Long
    Dim v As Variant, k As Long, n As Long, txt As String, a As String, x As Double, dy As Long, num As Long, nz As Long
    Dim dateFormatted As Boolean, t As String, kept As Long, rowHasData As Boolean, rowMap() As Long, longText As Long, txtLen As Long
    dataOK = False: matched = 0: nr = 0: nc = 0
    If activeSet < 1 Or activeSet > SetCount() Then Exit Sub
    Set w = WS(SheetName(activeSet))
    h = CLng(WS(META).Cells(activeSet + 3, 4).Value2)
    rr = CLng(WS(META).Cells(activeSet + 3, 5).Value2)
    cc = CLng(WS(META).Cells(activeSet + 3, 6).Value2)
    If h < 1 Or h >= rr Then Exit Sub
    raw = w.Range("A1").Resize(rr, cc).Value2
    nc = cc: nr = rr - h
    ReDim rowMap(1 To nr)
    For r=1 To nr
        rowHasData=False
        For c=1 To nc
            If Not EmptyValue(raw(r+h,c)) Then rowHasData=True:Exit For
        Next c
        If rowHasData Then kept=kept+1:rowMap(kept)=r+h
    Next r
    nr=kept
    If nr=0 Then Exit Sub
    ReDim data(1 To nr, 1 To nc): ReDim fields(1 To nc): ReDim types(1 To nc): ReDim inferred(1 To nc)
    ReDim validCounts(1 To nc): ReDim missingCounts(1 To nc)
    For c = 1 To nc
        txt = CellText(raw(h, c))
        If txt = "(Blank)" Then txt = "Column " & CStr(c)
        a = txt: n = 1
        For k = 1 To c - 1
            If StrComp(a, fields(k), vbTextCompare) = 0 Then n = n + 1: a = txt & " (" & n & ")": k = 0
        Next k
        fields(c) = a: dy = 0: num = 0: nz = 0:longText=0
        dateFormatted = InStr(1, w.Cells(h + 1, c).NumberFormat, "yy", vbTextCompare) > 0
        For r = 1 To nr
            v = raw(rowMap(r), c): data(r, c) = v
            If EmptyValue(v) Then
                missingCounts(c) = missingCounts(c) + 1
            Else
                nz = nz + 1
                If Len(CellText(v))>60 Then longText=longText+1
                If DateNumber(v, x, dateFormatted) Then dy = dy + 1
                If NumericValue(v, x) Then num = num + 1
            End If
        Next r
        validCounts(c) = nz
        If nz = 0 Then
            t = "Empty"
        ElseIf IdentifierName(fields(c)) Then
            t = "Identifier"
        ElseIf dy / nz >= 0.9 Then
            t = "Date"
        ElseIf num / nz >= 0.9 Then
            t = "Number"
        ElseIf longText*2>=nz Then
            t="Text"
        Else
            t = "Category"
        End If
        inferred(c) = t: types(c) = t
    Next c
    ReDim filterEnabled(1 To nc): ReDim filterText(1 To nc)
    ReDim filterMinimum(1 To nc): ReDim filterMaximum(1 To nc)
    If groupCol = 0 Then
        For c=1 To nc
            If types(c)="Date" Then groupCol=c: Exit For
        Next c
        If groupCol=0 Then
            For c=1 To nc
                If types(c)="Category" Then groupCol=c: Exit For
            Next c
        End If
    End If
    dataOK = True
    V6Auto
End Sub
Private Function Passes(ByVal r As Long) As Boolean
    Dim x As Double, v As Variant, t As String, c As Long
    Passes = True
    For c = 1 To nc
        If filterEnabled(c) Then
            v = data(r, c): t = types(c)
            If t = "Date" Then
                If Not DateNumber(v, x, True) Then Passes = False: Exit Function
                If x < filterMinimum(c) Or x > filterMaximum(c) Then Passes = False: Exit Function
            ElseIf t = "Number" Then
                If Not NumericValue(v, x) Then Passes = False: Exit Function
                If x < filterMinimum(c) Or x > filterMaximum(c) Then Passes = False: Exit Function
            Else
                If StrComp(CellText(v), filterText(c), vbTextCompare) <> 0 Then Passes = False: Exit Function
            End If
        End If
    Next c
End Function
Private Sub Recount()
    Dim r As Long
    matched = 0
    If Not dataOK Then Exit Sub
    For r = 1 To nr
        If Passes(r) Then matched = matched + 1
    Next r
End Sub

Private Sub StartPage()
    Dim w As Worksheet, sh As Shape, i As Long
    Set w = EnsureSheet("Start"): w.Visible = xlSheetVisible
    For i = w.Shapes.Count To 1 Step -1: w.Shapes(i).Delete: Next i
    w.Cells.Clear: w.Range("B2:L21").Interior.Color = RGB(247, 249, 252)
    w.Columns("B:L").ColumnWidth = 13
    w.Range("B4").Value = "Data Studio": w.Range("B4").Font.Name = "Arial": w.Range("B4").Font.Size = 28: w.Range("B4").Font.Bold = True
    w.Range("B7").Value = "Excel VBA analytics workspace  |  Allen Su": w.Range("B7").Font.Name = "Arial": w.Range("B7").Font.Size = 12
    w.Range("B15").Value = "Enable macros if prompted.": w.Range("B15").Font.Name = "Arial"
    Set sh = w.Shapes.AddShape(msoShapeRoundedRectangle, w.Range("B10").Left, w.Range("B10").Top, 310, 54)
    sh.Name = "OpenDataStudio": sh.Fill.ForeColor.RGB = COL_BLUE: sh.Line.Visible = msoFalse
    sh.TextFrame2.TextRange.Text = "Open Data Studio": sh.TextFrame2.TextRange.Font.Name = "Arial"
    sh.TextFrame2.TextRange.Font.Size = 16: sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = COL_WHITE
    sh.TextFrame2.VerticalAnchor = msoAnchorMiddle: sh.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    sh.OnAction = OwnMacro("StudioLaunch")
End Sub
Public Sub Auto_Open(): StudioLaunch: End Sub
Public Sub StudioLaunch()
    On Error GoTo fail
    Call EnsureStructure: StartPage
    lang = (WS(CONFIG).Range("B1").Value2 = "ZH")
    activeSet = CLng(Val(WS(CONFIG).Range("B2").Value2))
    ResetFilterState
    If activeSet > 0 Then LoadActive
    confirmed = False: page=1: Render "Sources"
    Exit Sub
fail:
    MsgBox "Unable to open Data Studio: " & Err.Description, vbExclamation
End Sub
Public Sub StudioBack(): StartPage: WS("Start").Activate: HideInternal: End Sub
Public Sub StudioLanguage()
    lang = Not lang: WS(CONFIG).Range("B1").Value2 = IIf(lang,"ZH","EN"): Render currentView
End Sub
Private Sub Head(ByVal view As String, ByVal ttl As String, ByVal subttl As String)
    V6Head (view="Fields" Or view="Type" Or view="Sources")
    TextAt "SecondaryTitle",ttl,25,56,660,30,22,COL_INK,True
    TextAt "SecondaryHint",subttl,25,83,1070,17,10,COL_SUB
End Sub
Private Sub Render(ByVal view As String)
    On Error GoTo failed
    Application.ScreenUpdating = False
    If Not dataOK And view <> "Sources" And view <> "Guide" Then view = "Sources"
    currentView = view
    Select Case view
        Case "Sources": V6Sources
        Case "Fields": RenderFields
        Case "Pick": V6Pick
        Case "Type": RenderType
        Case "Filters": V6Dashboard
        Case "Numeric": V6Numeric
        Case "Calendar": V6Calendar
        Case "Report": V6Dashboard
        Case "Details": V6Details
        Case "Guide": RenderGuide
    End Select
    Application.ScreenUpdating = True
    Exit Sub
failed:
    Application.ScreenUpdating = True
    MsgBox "Interface error: " & Err.Description, vbExclamation
End Sub
Public Sub StudioSources(): Render "Sources": End Sub
Public Sub StudioFields(): page=1: Render "Fields": End Sub
Public Sub StudioFilterMenu(): Recount: Render "Report": End Sub
Public Sub StudioReport(): detailCol6=0:detailKey6="": Recount: Render "Report": End Sub
Public Sub StudioDetails(): detailCol6=0:detailKey6="": Recount: Render "Details": End Sub
Public Sub StudioGuide(): Render "Guide": End Sub
Public Sub StudioImport()
    Dim p As Variant
    p = Application.GetOpenFilename(Title:="Data Studio - Choose Excel or CSV")
    If VarType(p) = vbBoolean Then Exit Sub
    On Error GoTo fail
    ImportBook CStr(p)
    Render "Sources"
    Exit Sub
fail:
    MsgBox Err.Description, vbExclamation
    Render "Sources"
End Sub
Private Sub RenderSources()
    Dim count As Long, nm As String, i As Long
    count=SetCount()
    Head "Sources",T("Import data", "532F 5165 8CC7 6599"),T("Add any tabular Excel or CSV file. Each worksheet becomes a dataset.", "532F 5165 4EFB 4F55 0020 0045 0078 0063 0065 006C 0020 6216 0020 0043 0053 0056 0020 8868 683C FF0C 6BCF 500B 5DE5 4F5C 8868 53EF 7368 7ACB 5206 6790 3002")
    Panel "Import",215,100,890,104
    TextAt "ImportTitle",T("Data sources", "8CC7 6599 4F86 6E90") & "   " & count,235,117,580,28,18,COL_INK,True
    TextAt "ImportNote",T("Original files remain unchanged.", "539F 59CB 6A94 6848 4FDD 6301 4E0D 8B8A 3002"),235,153,580,20,11,COL_SUB
    Btn "Add",T("Add file", "52A0 5165 6A94 6848"),925,130,160,36,"StudioImport",True
    Panel "Dataset",215,219,890,195
    If count=0 Then
        TextAt "NoData",T("No data imported", "5C1A 672A 532F 5165 4EFB 4F55 8CC7 6599"),235,239,810,30,18,COL_SUB,True
        TextAt "NoData2",T("Choose a file to unlock field detection, filters and reports.", "532F 5165 5F8C 81EA 52D5 8FA8 8B58 6B04 4F4D FF0C 89E3 9396 7BE9 9078 8207 5831 8868 3002"),235,288,810,25,12,COL_SUB
    Else
        nm=CStr(WS(META).Cells(activeSet+3,2).Value2) & " / " & CStr(WS(META).Cells(activeSet+3,3).Value2)
        TextAt "Active",T("Active dataset", "76EE 524D 8CC7 6599 96C6"),235,232,600,24,13,COL_SUB,True
        TextAt "ActiveLabel",Left$(nm,80),235,268,640,28,17,COL_INK,True
        Btn "PickDataset",T("Switch dataset", "5207 63DB 8CC7 6599 96C6"),925,265,160,35,"StudioPickDataset"
        TextAt "Stats",Format$(nr,"#,##0") & " rows    |    " & nc & " columns",235,315,620,26,12,COL_GREEN,True
        TextAt "HeaderLabel",T("Detected header row: ", "8FA8 8B58 8868 982D FF1A 7B2C 0020") & WS(META).Cells(activeSet+3,4).Value2,235,359,570,23,12,COL_SUB
        Btn "HeaderBack","- 1",785,354,85,32,"StudioHeaderBack"
        Btn "HeaderNext","+ 1",885,354,85,32,"StudioHeaderNext"
    End If
    Panel "Preview",215,428,890,198
    TextAt "PreviewTitle",T("Preview", "8CC7 6599 9810 89BD"),235,443,750,24,16,COL_INK,True
    If dataOK Then QuickPreview 239,473,6,4 Else TextAt "BlankPreview",T("A preview will appear after importing.", "532F 5165 5F8C 5C07 5728 6B64 986F 793A 8CC7 6599 9810 89BD 3002"),235,500,820,30,12,COL_SUB
    Btn "Continue",T("Review fields", "6AA2 8996 6B04 4F4D"),890,641,215,32,IIf(dataOK,"StudioFields",""),dataOK
End Sub
Private Sub QuickPreview(ByVal x As Long,ByVal y As Long,ByVal maxC As Long,ByVal maxR As Long)
    Dim r As Long,c As Long,w As Long,v As String,shown As Long
    If Not dataOK Then Exit Sub
    maxC=WorksheetFunction.Min(maxC,nc):w=830 \ maxC
    For c=1 To maxC
        TextAt "PreviewHeader" & c,Left$(fields(c),20),x+(c-1)*w,y,w-8,19,10,COL_INK,True
    Next c
    For r=1 To nr
        If Passes(r) Then
            shown=shown+1
            For c=1 To maxC
                v=DisplayCell(r,c)
                TextAt "Preview" & shown & "_" & c,Left$(v,22),x+(c-1)*w,y+shown*25,w-8,19,10,COL_SUB
            Next c
            If shown>=maxR Then Exit For
        End If
    Next r
End Sub
Private Function DisplayCell(ByVal r As Long,ByVal c As Long) As String
    Dim x As Double
    If types(c)="Date" And DateNumber(data(r,c),x,True) Then
        DisplayCell=Format$(CDate(x),"yyyy-mm-dd")
    Else
        DisplayCell=CellText(data(r,c))
    End If
End Function
Private Sub HeaderShift(ByVal n As Long)
    Dim row As Long,limit As Long
    If Not dataOK Then Exit Sub
    row=CLng(WS(META).Cells(activeSet+3,4).Value2)+n
    limit=CLng(WS(META).Cells(activeSet+3,5).Value2)-1
    If row<1 Or row>limit Then Exit Sub
    WS(META).Cells(activeSet+3,4).Value2=row
    Call DoEvents: ResetFilterState: LoadActive: Render "Sources"
End Sub
Public Sub StudioHeaderBack(): HeaderShift -1: End Sub
Public Sub StudioHeaderNext(): HeaderShift 1: End Sub
Private Sub RenderFields()
    Dim i As Long,j As Long,y As Long
    If page<1 Or page>((nc+PAGE_SIZE-1) \ PAGE_SIZE) Then page=1
    Head "Fields",T("Review fields", "6AA2 8996 6B04 4F4D"),T("Detected types are suggestions. Choose a field to correct its type.", "6B04 4F4D 985E 578B 70BA 81EA 52D5 8FA8 8B58 7D50 679C FF0C 53EF 9EDE 64CA 4FEE 6B63 3002")
    Panel "FieldsPanel",215,100,890,505
    TextAt "F1",T("Field", "6B04 4F4D"),235,115,325,22,12,COL_SUB,True
    TextAt "F2",T("Type", "985E 578B"),580,115,180,22,12,COL_SUB,True
    TextAt "F3",T("Missing", "7F3A 5931 503C"),820,115,170,22,12,COL_SUB,True
    For j=1 To PAGE_SIZE
        i=(page-1)*PAGE_SIZE+j:If i>nc Then Exit For
        y=148+(j-1)*51
        TextAt "fn" & j,Left$(fields(i),35),235,y,320,32,12,COL_INK,True
        Btn "pick" & j,types(i),575,y,200,32,"StudioSlot" & j,False,True
        TextAt "Missing" & j,Format$(missingCounts(i),"#,##0") & " / " & nr,820,y,220,32,11,COL_SUB
    Next j
    PageButtons nc
    Btn "Next",T("Start analysis","958B 59CB 5206 6790"),878,641,228,32,"StudioFilterMenu",True
End Sub
Private Sub RenderType()
    Dim opts As Variant,i As Long
    Head "Type",T("Choose field type", "9078 64C7 6B04 4F4D 985E 578B"),fields(filterCol)
    Panel "TypeCard",215,100,890,380
    opts=Array("Category","Number","Date","Identifier","Text")
    For i=0 To 4
        Btn "Type" & i,CStr(opts(i)),245,130+i*63,830,50,"StudioType" & i,False,types(filterCol)=CStr(opts(i))
    Next i
    Btn "TypeBack",T("Back", "8FD4 56DE"),920,550,180,34,"StudioFields"
End Sub
Private Sub AssignType(ByVal i As Long)
    types(filterCol)=Choose(i+1,"Category","Number","Date","Identifier","Text")
    filterEnabled(filterCol)=False
    If groupCol=filterCol Then groupCol=0
    If metricCol=filterCol Then metricCol=0:metricOp="Count"
    V6Auto
    Render "Fields"
End Sub
Public Sub StudioType0(): AssignType 0: End Sub
Public Sub StudioType1(): AssignType 1: End Sub
Public Sub StudioType2(): AssignType 2: End Sub
Public Sub StudioType3(): AssignType 3: End Sub
Public Sub StudioType4(): AssignType 4: End Sub
Private Sub PageButtons(ByVal count As Long)
    If page>1 Then Btn "Previous","<  Previous",235,553,140,32,"StudioPrevious"
    TextAt "Page",CStr(page) & " / " & WorksheetFunction.Max(1,(count+PAGE_SIZE-1) \ PAGE_SIZE),475,557,170,23,12,COL_SUB
    If page*PAGE_SIZE<count Then Btn "NextPage","Next  >",930,553,140,32,"StudioNextPage"
End Sub
Public Sub StudioPrevious(): If page>1 Then page=page-1: Render currentView
End Sub
Public Sub StudioNextPage(): page=page+1: Render currentView: End Sub
Private Sub InitPick(ByVal mode As String)
    selectionType=mode:page=1:selectionN=0
    ReDim selectionLabels(1 To WorksheetFunction.Max(nc,SetCount(),1))
    ReDim selectionIds(1 To WorksheetFunction.Max(nc,SetCount(),1))
End Sub
Private Sub AddChoice(ByVal label As String,ByVal id As Long)
    selectionN=selectionN+1
    If selectionN>UBound(selectionLabels) Then
        ReDim Preserve selectionLabels(1 To selectionN+100)
        ReDim Preserve selectionIds(1 To selectionN+100)
    End If
    selectionLabels(selectionN)=label:selectionIds(selectionN)=id
End Sub
Public Sub StudioPickDataset()
    Dim i As Long
    InitPick "dataset"
    For i=1 To SetCount()
        AddChoice Left$(WS(META).Cells(i+3,2).Value2 & " / " & WS(META).Cells(i+3,3).Value2,75),i
    Next i
    Render "Pick"
End Sub
Private Sub RenderPick()
    Dim i As Long,j As Long,y As Long
    Head "Pick",T("Choose an option", "9078 64C7 9805 76EE"),selectionType
    Panel "PickCard",215,100,890,505
    For j=1 To PAGE_SIZE
        i=(page-1)*PAGE_SIZE+j:If i>selectionN Then Exit For
        y=135+(j-1)*51
        Btn "pick" & j,Left$(selectionLabels(i),76),235,y,846,42,"StudioSlot" & j
    Next j
    PageButtons selectionN
    Btn "Done",T("Back", "8FD4 56DE"),925,641,180,32,"StudioPickBack"
End Sub
Public Sub StudioPickBack()
    If selectionType="dataset" Then
        Render "Sources"
    ElseIf Left$(selectionType,6)="filter" Then
        Render "Report"
    Else
        Render "Report"
    End If
End Sub
Private Sub PickSlot(ByVal j As Long)
    Dim i As Long,id As Long
    i=(page-1)*PAGE_SIZE+j
    If currentView="Fields" Then
        If i<=nc Then filterCol=i:Render "Type"
        Exit Sub
    End If
    If i>selectionN Then Exit Sub
    id=selectionIds(i)
    Select Case selectionType
    Case "dataset"
        activeSet=id:WS(CONFIG).Range("B2").Value2=id:ResetFilterState:LoadActive:Render "Sources"
    Case "filter field"
        filterCol=id:OpenFilterEditor
    Case "filter value"
        If id=0 Then
            filterEnabled(filterCol)=False
        Else
            filterEnabled(filterCol)=True:filterText(filterCol)=selectionLabels(i)
        End If
        Call Recount:Render "Report"
    Case "group"
        groupCol=id:Render "Report"
    Case "metric"
        metricCol=id
        If id=0 Then metricOp="Count":Render "Report" Else StudioMetricOp
    Case "measure"
        If id=1 And metricCol>0 Then
            If Not V6Additive(fields(metricCol)) Then
                If MsgBox(T("This field may not be additive. Sum the source values anyway?","6B64 6B04 4F4D 672A 5FC5 9069 5408 52A0 7E3D FF0C 4ECD 8981 52A0 7E3D 539F 59CB 6578 503C 55CE FF1F"),vbYesNo+vbExclamation)=vbNo Then Render "Report":Exit Sub
            End If
        End If
        metricOp=Choose(id,"Sum","Average","Min","Max"):Render "Report"
    End Select
End Sub
Public Sub StudioSlot1(): PickSlot 1: End Sub
Public Sub StudioSlot2(): PickSlot 2: End Sub
Public Sub StudioSlot3(): PickSlot 3: End Sub
Public Sub StudioSlot4(): PickSlot 4: End Sub
Public Sub StudioSlot5(): PickSlot 5: End Sub
Public Sub StudioSlot6(): PickSlot 6: End Sub
Public Sub StudioSlot7(): PickSlot 7: End Sub
Public Sub StudioSlot8(): PickSlot 8: End Sub

Private Function FilterSummary(ByVal i As Long) As String
    If Not filterEnabled(i) Then FilterSummary="All": Exit Function
    Select Case types(i)
    Case "Date": FilterSummary=Format$(CDate(filterMinimum(i)),"yyyy-mm-dd") & " - " & Format$(CDate(filterMaximum(i)),"yyyy-mm-dd")
    Case "Number": FilterSummary=Format$(filterMinimum(i),"0.##") & " - " & Format$(filterMaximum(i),"0.##")
    Case Else:FilterSummary=filterText(i)
    End Select
End Function
Private Sub RenderFilters()
    Dim c As Long,y As Long,n As Long
    Recount
    Head "Filters",T("Filters", "7BE9 9078 689D 4EF6"),T("Select fields that matter. Filters on different fields combine together.", "4F9D 5BE6 969B 6B04 4F4D 7BE9 9078 FF1B 4E0D 540C 6B04 4F4D 689D 4EF6 6703 5171 540C 751F 6548 3002")
    Panel "FC",215,100,890,405
    TextAt "fTitle",T("Active filters", "5DF2 8A2D 5B9A 689D 4EF6"),235,119,570,24,16,COL_INK,True
    For c=1 To nc
        If filterEnabled(c) Then
            n=n+1
            If n<=6 Then
                y=159+(n-1)*48
                TextAt "FL" & n,Left$(fields(c),30),235,y,315,30,12,COL_INK,True
                TextAt "FV" & n,Left$(FilterSummary(c),55),555,y,505,30,12,COL_SUB
            End If
        End If
    Next c
    If n=0 Then TextAt "NoFilters",T("No filters applied. All records are included.", "5C1A 672A 8A2D 5B9A 689D 4EF6 FF0C 76EE 524D 5305 542B 5168 90E8 8CC7 6599 3002"),235,170,820,30,12,COL_SUB
    If n>6 Then TextAt "ExtraFilters","+" & (n-6) & " more",235,450,820,22,10,COL_SUB
    Btn "ChooseFilter",T("Choose field", "9078 64C7 7BE9 9078 6B04 4F4D"),235,450,220,32,"StudioFilterField",True
    Btn "ClearFilters",T("Reset all", "91CD 8A2D 5168 90E8"),865,450,220,32,"StudioClearFilters"
    Panel "Result",215,520,890,98
    TextAt "Matches",Format$(matched,"#,##0") & " / " & Format$(nr,"#,##0") & " " & T("records", "7B46 8CC7 6599"),235,536,800,39,24,COL_GREEN,True
    Btn "NextReport",T("View report", "67E5 770B 5831 8868"),880,641,225,32,"StudioReport",True
End Sub
Public Sub StudioFilterField()
    Dim i As Long
    InitPick "filter field"
    For i=1 To nc
        If types(i)<>"Empty" Then AddChoice fields(i) & "  |  " & types(i) & "  |  " & FilterSummary(i),i
    Next i
    Render "Pick"
End Sub
Public Sub StudioClearFilters()
    Dim i As Long
    For i=1 To nc:filterEnabled(i)=False:Next i
    Call Recount:Render "Report"
End Sub
Private Sub FindBounds(ByVal dateField As Boolean,ByRef lo As Double,ByRef hi As Double,ByRef found As Boolean)
    Dim r As Long,x As Double,ok As Boolean
    For r=1 To nr
        If dateField Then ok=DateNumber(data(r,filterCol),x,True) Else ok=NumericValue(data(r,filterCol),x)
        If ok Then
            If Not found Then lo=x:hi=x:found=True
            If x<lo Then lo=x
            If x>hi Then hi=x
        End If
    Next r
End Sub
Private Sub OpenFilterEditor()
    Dim vals As Collection,r As Long,txt As String,ok As Boolean,lo As Double,hi As Double
    If types(filterCol)="Date" Or types(filterCol)="Number" Then
        FindBounds types(filterCol)="Date",lo,hi,ok
        If Not ok Then MsgBox "No valid values for this field.",vbExclamation:Render "Report":Exit Sub
        If types(filterCol)="Date" Then
            dateMin=CDate(lo):dateMax=CDate(hi)
            chosenStart=dateMin:chosenEnd=dateMax
            If filterEnabled(filterCol) Then chosenStart=CDate(filterMinimum(filterCol)):chosenEnd=CDate(filterMaximum(filterCol))
            Render "Numeric"
        Else
            minNum=lo:maxNum=hi:filterLo=lo:filterHi=hi
            If filterEnabled(filterCol) Then filterLo=filterMinimum(filterCol):filterHi=filterMaximum(filterCol)
            Render "Numeric"
        End If
        Exit Sub
    End If
    Set vals=New Collection:InitPick "filter value"
    AddChoice T("All values", "6240 6709 503C"),0
    For r=1 To nr
        txt=CellText(data(r,filterCol))
        On Error Resume Next
        vals.Add txt,"K" & txt
        ok=(Err.Number=0):Err.Clear
        On Error GoTo 0
        If ok Then AddChoice txt,selectionN
        If selectionN>2000 Then
            Call V6ExactFilter:Exit Sub
        End If
    Next r
    Render "Pick"
End Sub
Private Sub RenderNumeric()
    Dim d As Boolean
    d=(types(filterCol)="Date")
    Head "Numeric",Left$(fields(filterCol),55),T("Choose an inclusive range.", "9078 64C7 5305 542B 8D77 59CB 53CA 7D50 675F 503C 7684 7BC4 570D 3002")
    Panel "Range",215,100,890,300
    TextAt "Lo",T("From", "8D77 59CB"),240,127,350,27,15,COL_SUB,True
    TextAt "Hi",T("To", "7D50 675F"),680,127,350,27,15,COL_SUB,True
    If d Then
        Btn "Start",Format$(chosenStart,"yyyy-mm-dd"),240,176,395,49,"StudioDateStart",False,True
        Btn "End",Format$(chosenEnd,"yyyy-mm-dd"),680,176,395,49,"StudioDateEnd",False,True
        TextAt "Bounds",Format$(dateMin,"yyyy-mm-dd") & "  -  " & Format$(dateMax,"yyyy-mm-dd"),240,264,810,30,12,COL_SUB
    Else
        Btn "Start",Format$(filterLo,"0.##"),240,176,395,49,"StudioNumberStart",False,True
        Btn "End",Format$(filterHi,"0.##"),680,176,395,49,"StudioNumberEnd",False,True
        TextAt "Bounds",Format$(minNum,"0.##") & "  -  " & Format$(maxNum,"0.##"),240,264,810,30,12,COL_SUB
    End If
    Btn "NoFilter",T("Clear this filter", "53D6 6D88 6B64 689D 4EF6"),240,448,225,34,"StudioClearOne"
    Btn "Cancel",T("Back", "8FD4 56DE"),690,448,180,34,"StudioFilterMenu"
    Btn "Apply",T("Apply range", "5957 7528 7BC4 570D"),885,448,220,34,"StudioApplyRange",True
End Sub
Public Sub StudioNumberStart(): NumberInput True: End Sub
Public Sub StudioNumberEnd(): NumberInput False: End Sub
Private Sub NumberInput(ByVal isStart As Boolean)
    Dim v As Variant,x As Double
    v=Application.InputBox("Enter a number within the displayed range.","Range",IIf(isStart,filterLo,filterHi),Type:=1)
    If VarType(v)=vbBoolean Then Exit Sub
    x=CDbl(v)
    If x<minNum Or x>maxNum Or (isStart And x>filterHi) Or (Not isStart And x<filterLo) Then MsgBox "Invalid range.",vbExclamation:Exit Sub
    If isStart Then filterLo=x Else filterHi=x
    Render "Numeric"
End Sub
Public Sub StudioClearOne(): filterEnabled(filterCol)=False:Render "Report":End Sub
Public Sub StudioApplyRange()
    Dim startValue As Double,endValue As Double
    If types(filterCol)="Date" Then
        startValue=CDbl(chosenStart)
        endValue=CDbl(chosenEnd)
        If currentView="Numeric" Then
            If Not DateNumber(WS("Studio").Shapes("Start").TextFrame2.TextRange.Text,startValue,False) Then Exit Sub
            If Not DateNumber(WS("Studio").Shapes("End").TextFrame2.TextRange.Text,endValue,False) Then Exit Sub
        End If
        If startValue>endValue Then Exit Sub
        filterMinimum(filterCol)=startValue
        filterMaximum(filterCol)=endValue
    Else
        filterMinimum(filterCol)=filterLo
        filterMaximum(filterCol)=filterHi
    End If
    filterEnabled(filterCol)=True
    Recount
    Render "Report"
End Sub
Public Sub StudioDateStart()
    dateTarget="Start"
    calendarAt=DateSerial(Year(chosenStart),Month(chosenStart),1)
    Render "Calendar"
End Sub
Public Sub StudioDateEnd()
    dateTarget="End"
    calendarAt=DateSerial(Year(chosenEnd),Month(chosenEnd),1)
    Render "Calendar"
End Sub
Private Sub CalendarLimits(ByRef lo As Date,ByRef hi As Date)
    lo=dateMin
    hi=dateMax
    If dateTarget="Start" Then
        hi=chosenEnd
    Else
        lo=chosenStart
    End If
End Sub
Private Sub RenderCalendar()
    Dim lo As Date,hi As Date,a As Date,d As Date,j As Long,col As Long,row As Long,dayN As Long,ok As Boolean,labels As Variant,sel As Date
    CalendarLimits lo,hi:sel=IIf(dateTarget="Start",chosenStart,chosenEnd)
    Head "Calendar",IIf(dateTarget="Start",T("Start date", "958B 59CB 65E5 671F"),T("End date", "7D50 675F 65E5 671F")),T("Choose year, month and day.", "9078 64C7 5E74 3001 6708 3001 65E5 3002")
    Panel "CalCard",215,100,890,530
    Btn "YearBack","<< Year",239,125,105,34,IIf(calendarAt>DateSerial(Year(lo),Month(lo),1),"StudioCalYearBack","")
    Btn "MonthBack","<",356,125,52,34,IIf(calendarAt>DateSerial(Year(lo),Month(lo),1),"StudioCalMonthBack","")
    TextAt "CalMonth",Format$(calendarAt,"yyyy-mm"),500,120,250,42,24,COL_INK,True
    Btn "MonthNext",">",925,125,52,34,IIf(DateAdd("m",1,calendarAt)<=hi,"StudioCalMonthNext","")
    Btn "YearNext","Year >>",987,125,94,34,IIf(DateAdd("m",1,calendarAt)<=hi,"StudioCalYearNext","")
    labels=Array("Mon","Tue","Wed","Thu","Fri","Sat","Sun")
    For col=0 To 6:TextAt "Week" & col,CStr(labels(col)),269+col*116,181,78,24,12,COL_SUB,True:Next col
    a=calendarAt-(Weekday(calendarAt,vbMonday)-1)
    For j=0 To 41
        d=a+j:dayN=Day(d):col=j Mod 7:row=j \ 7
        If Month(d)=Month(calendarAt) Then
            ok=(d>=lo And d<=hi)
            Btn "Day" & dayN,CStr(dayN),247+col*116,215+row*55,105,47,IIf(ok,"StudioCalDay" & dayN,""),ok And d=sel
        End If
    Next j
    TextAt "Bounds",Format$(lo,"yyyy-mm-dd") & " - " & Format$(hi,"yyyy-mm-dd"),247,574,660,24,12,COL_SUB
    Btn "Cancel",T("Cancel", "53D6 6D88"),942,574,140,32,"StudioCalCancel"
End Sub
Public Sub StudioCalCancel(): Render "Numeric": End Sub
Private Sub ShiftCal(ByVal n As Long)
    Dim d As Date,lo As Date,hi As Date
    CalendarLimits lo,hi
    d=DateSerial(Year(calendarAt),Month(calendarAt)+n,1)
    If d<DateSerial(Year(lo),Month(lo),1) Then d=DateSerial(Year(lo),Month(lo),1)
    If d>DateSerial(Year(hi),Month(hi),1) Then d=DateSerial(Year(hi),Month(hi),1)
    calendarAt=d
    Render "Calendar"
End Sub
Public Sub StudioCalYearBack()
    ShiftCal -12
End Sub
Public Sub StudioCalYearNext()
    ShiftCal 12
End Sub
Public Sub StudioCalMonthBack()
    ShiftCal -1
End Sub
Public Sub StudioCalMonthNext()
    ShiftCal 1
End Sub
Private Sub SelectCalDay(ByVal n As Long)
    Dim d As Date,lo As Date,hi As Date
    CalendarLimits lo,hi
    d=DateSerial(Year(calendarAt),Month(calendarAt),n)
    If Month(d)<>Month(calendarAt) Or d<lo Or d>hi Then Exit Sub
    If dateTarget="Start" Then
        chosenStart=d
    Else
        chosenEnd=d
    End If
    Render "Numeric"
End Sub
Public Sub StudioCalDay1(): SelectCalDay 1:End Sub
Public Sub StudioCalDay2(): SelectCalDay 2:End Sub
Public Sub StudioCalDay3(): SelectCalDay 3:End Sub
Public Sub StudioCalDay4(): SelectCalDay 4:End Sub
Public Sub StudioCalDay5(): SelectCalDay 5:End Sub
Public Sub StudioCalDay6(): SelectCalDay 6:End Sub
Public Sub StudioCalDay7(): SelectCalDay 7:End Sub
Public Sub StudioCalDay8(): SelectCalDay 8:End Sub
Public Sub StudioCalDay9(): SelectCalDay 9:End Sub
Public Sub StudioCalDay10(): SelectCalDay 10:End Sub
Public Sub StudioCalDay11(): SelectCalDay 11:End Sub
Public Sub StudioCalDay12(): SelectCalDay 12:End Sub
Public Sub StudioCalDay13(): SelectCalDay 13:End Sub
Public Sub StudioCalDay14(): SelectCalDay 14:End Sub
Public Sub StudioCalDay15(): SelectCalDay 15:End Sub
Public Sub StudioCalDay16(): SelectCalDay 16:End Sub
Public Sub StudioCalDay17(): SelectCalDay 17:End Sub
Public Sub StudioCalDay18(): SelectCalDay 18:End Sub
Public Sub StudioCalDay19(): SelectCalDay 19:End Sub
Public Sub StudioCalDay20(): SelectCalDay 20:End Sub
Public Sub StudioCalDay21(): SelectCalDay 21:End Sub
Public Sub StudioCalDay22(): SelectCalDay 22:End Sub
Public Sub StudioCalDay23(): SelectCalDay 23:End Sub
Public Sub StudioCalDay24(): SelectCalDay 24:End Sub
Public Sub StudioCalDay25(): SelectCalDay 25:End Sub
Public Sub StudioCalDay26(): SelectCalDay 26:End Sub
Public Sub StudioCalDay27(): SelectCalDay 27:End Sub
Public Sub StudioCalDay28(): SelectCalDay 28:End Sub
Public Sub StudioCalDay29(): SelectCalDay 29:End Sub
Public Sub StudioCalDay30(): SelectCalDay 30:End Sub
Public Sub StudioCalDay31(): SelectCalDay 31:End Sub

Public Sub StudioPickGroup()
    Dim i As Long
    InitPick "group":AddChoice "No group",0
    For i=1 To nc
        If types(i)="Date" Then
            AddChoice fields(i) & " (month)",i
        ElseIf types(i)="Category" Then
            If V6Cardinality(i)<=200 Then AddChoice fields(i),i
        End If
    Next i
    Render "Pick"
End Sub
Public Sub StudioPickMetric()
    Dim i As Long
    InitPick "metric":AddChoice "Count records",0
    For i=1 To nc
        If types(i)="Number" Then AddChoice fields(i),i
    Next i
    Render "Pick"
End Sub
Public Sub StudioMetricOp()
    InitPick "measure":AddChoice T("Sum","7E3D 548C"),1:AddChoice T("Average","5E73 5747"),2:AddChoice T("Min","6700 5C0F"),3:AddChoice T("Max","6700 5927"),4
    Render "Pick"
End Sub
Private Function GroupKey(ByVal r As Long) As String
    Dim x As Double
    If groupCol=0 Then GroupKey="All records":Exit Function
    If types(groupCol)="Date" Then
        If DateNumber(data(r,groupCol),x,True) Then GroupKey=Format$(CDate(x),"yyyy-mm") Else GroupKey="(Missing date)"
    Else
        GroupKey=CellText(data(r,groupCol))
    End If
End Function
Private Sub BuildReport()
    Dim w As Worksheet,gr As Collection,r As Long,i As Long,k As Long,n As Long
    Dim names() As String,totals() As Double,counts() As Long,low() As Double,high() As Double
    Dim key As String,x As Double,ok As Boolean,v As Double,overallN As Long,reportOut() As Variant,oldCount As Long
    Set w=WS("Report Data"):w.Cells.Clear
    Set gr=New Collection:ReDim names(1 To nr):ReDim totals(1 To nr):ReDim counts(1 To nr):ReDim low(1 To nr):ReDim high(1 To nr)
    matched=0:totalValue=0:meanValue=0:resultGroups=0
    For r=1 To nr
        If Passes(r) Then
            matched=matched+1:key=GroupKey(r)
            If metricCol=0 Then x=1:ok=True Else ok=NumericValue(data(r,metricCol),x)
            If ok Then
                k=0:On Error Resume Next:k=CLng(gr("K" & key)):Err.Clear:On Error GoTo 0
                If k=0 Then n=n+1:k=n:gr.Add k,"K" & key:names(k)=key
                If counts(k)=0 Then low(k)=x:high(k)=x
                counts(k)=counts(k)+1:totals(k)=totals(k)+x
                If x<low(k) Then low(k)=x
                If x>high(k) Then high(k)=x
                totalValue=totalValue+x:overallN=overallN+1
            End If
        End If
    Next r
    resultGroups=n
    If overallN>0 Then meanValue=totalValue/overallN
    w.Range("A1:C1").Value=Array("Group",metricOp,"Records with valid values")
    If n>0 Then
        ReDim reportOut(1 To n,1 To 3)
        For i=1 To n
            Select Case metricOp
            Case "Average":v=totals(i)/counts(i)
            Case "Min":v=low(i)
            Case "Max":v=high(i)
            Case Else:v=totals(i)
            End Select
            reportOut(i,1)=names(i):If Left$(names(i),1)="=" Then reportOut(i,1)="'" & names(i)
            reportOut(i,2)=v:reportOut(i,3)=counts(i)
        Next i
        w.Range("A2").Resize(n,3).Value2=reportOut
        If n>1 Then
            If groupCol>0 Then
                If types(groupCol)="Date" Then
                    w.Range("A1:C" & n+1).Sort Key1:=w.Range("A2"),Order1:=xlAscending,Header:=xlYes
                Else
                    w.Range("A1:C" & n+1).Sort Key1:=w.Range("B2"),Order1:=xlDescending,Header:=xlYes
                End If
            End If
        End If
    End If
    w.Rows(1).Font.Bold=True:w.Rows(1).Interior.Color=COL_BLUE_LIGHT
    w.Columns("A:C").AutoFit:w.Columns("B").NumberFormat="#,##0.00"
End Sub
Private Sub ReportChart()
    Dim co As ChartObject,ser As Series,w As Worksheet,c As Long,chartType As Long
    If resultGroups<1 Then Exit Sub
    Set w=WS("Report Data"):c=WorksheetFunction.Min(resultGroups,12)
    chartType=xlBarClustered
    If groupCol>0 Then
        If types(groupCol)="Date" Then chartType=xlLineMarkers:c=WorksheetFunction.Min(resultGroups,120)
    End If
    Set co=WS("Studio").ChartObjects.Add(237,285,825,275)
    With co.Chart
        .ChartType=chartType:.HasLegend=False:.HasTitle=False:.PlotVisibleOnly=False
        Set ser=.SeriesCollection.NewSeries
        ser.XValues=w.Range("A2:A" & c+1):ser.Values=w.Range("B2:B" & c+1)
        ser.Name=metricOp:ser.Format.Fill.ForeColor.RGB=COL_BLUE:ser.Format.Line.ForeColor.RGB=COL_BLUE
        .ChartArea.Format.Line.Visible=msoFalse
    End With
End Sub
Private Sub RenderReport()
    Dim groupName As String,metricName As String
    BuildReport
    groupName="All records":metricName="Count records"
    If groupCol>0 Then groupName=fields(groupCol)
    If metricCol>0 Then metricName=metricOp & " of " & fields(metricCol)
    Head "Report",T("Analysis report", "5206 6790 5831 8868"),Left$(CStr(WS(META).Cells(activeSet+3,2).Value2),90)
    Kpi "Rows",T("Matching records", "7B26 5408 689D 4EF6"),Format$(matched,"#,##0"),"",215,100
    Kpi "All",T("Total records", "7E3D 7B46 6578"),Format$(nr,"#,##0"),"",441,100
    Kpi "Columns",T("Columns", "6B04 4F4D"),CStr(nc),"",667,100
    Kpi "Groups",T("Groups", "5206 7D44"),CStr(resultGroups),"",893,100
    Panel "ChartPanel",215,214,890,365
    Btn "Group",Left$("Group: " & groupName,43),235,230,398,35,"StudioPickGroup",False,True
    Btn "Metric",Left$(metricName,43),645,230,440,35,"StudioPickMetric",False,True
    If matched>0 Then
        ReportChart
    Else
        TextAt "NoMatch",T("No matching records", "6C92 6709 7B26 5408 689D 4EF6 7684 8CC7 6599"),235,352,820,35,17,COL_SUB
    End If
    TextAt "ChartHint",T("Select a group and aggregate measure; chart shows up to 12 categories or 120 months.", "9078 64C7 5206 7D44 8207 904B 7B97 FF1B 5716 5F62 6700 591A 986F 793A 5341 4E8C 985E 6216 4E00 767E 4E8C 5341 500B 6708 3002"),235,552,815,20,10,COL_SUB
    Btn "Details",T("View report data", "67E5 770B 5831 8868 6578 64DA"),695,620,200,34,"StudioOpenReport"
    Btn "Export",T("Export report", "532F 51FA 5831 8868"),910,620,195,34,"StudioExportReport",True
End Sub
Private Sub BuildDetail()
    Dim w As Worksheet,r As Long,c As Long,k As Long,out() As Variant,detailN As Long
    For r=1 To nr:If V6DetailPass(r) Then detailN=detailN+1
    Next r
    Call Recount:Set w=WS("Filtered Data"):w.Visible=xlSheetVisible:w.Activate:w.Cells.Clear
    For c=1 To nc:w.Cells(1,c).Value2=fields(c):Next c
    If detailN>0 Then
        ReDim out(1 To detailN,1 To nc)
        For r=1 To nr
            If V6DetailPass(r) Then
                k=k+1
                For c=1 To nc
                    out(k,c)=data(r,c)
                    If VarType(out(k,c))=vbString Then
                        If Left$(CStr(out(k,c)),1)="=" Then out(k,c)="'" & CStr(out(k,c))
                    End If
                Next c
            End If
        Next r
        w.Range("A2").Resize(detailN,nc).Value2=out
        For c=1 To nc
            If types(c)="Date" Then w.Columns(c).NumberFormat="yyyy-mm-dd"
        Next c
    End If
    w.Rows(1).Font.Bold=True:w.Rows(1).Interior.Color=COL_BLUE_LIGHT:w.Range(w.Cells(1,1),w.Cells(1,nc)).EntireColumn.AutoFit
    Application.Calculate:DoEvents
End Sub
Private Sub RenderDetails()
    Recount
    Head "Details",T("Filtered records", "7BE9 9078 660E 7D30"),Format$(matched,"#,##0") & " / " & Format$(nr,"#,##0")
    Panel "Preview",215,100,890,480
    QuickPreview 235,130,6,14
    Btn "Open",T("Open data sheet", "958B 555F 660E 7D30 5DE5 4F5C 8868"),660,620,210,34,"StudioOpenDetail"
    Btn "Export",T("Export details", "532F 51FA 660E 7D30"),885,620,220,34,"StudioExportDetail",True
End Sub
Public Sub StudioOpenDetail(): BuildDetail:WS("Filtered Data").Visible=xlSheetVisible:WS("Filtered Data").Activate:End Sub
Public Sub StudioOpenReport(): V6WriteReport:WS("Report Data").Visible=xlSheetVisible:WS("Report Data").Activate:End Sub
Public Sub StudioExportDetail(): BuildDetail: ExportSheet "Filtered Data","Data_Studio_Details.xlsx":End Sub
Public Sub StudioExportReport(): V6WriteReport: ExportSheet "Report Data","Data_Studio_Report.xlsx":End Sub
Private Sub ExportSheet(ByVal nm As String,ByVal suggested As String)
    Dim p As Variant,w As Workbook
    If matched=0 Then MsgBox "No matching records to export.",vbInformation:Exit Sub
    If nm="Filtered Data" Then
        If Len(CellText(WS(nm).Cells(2,1).Value2))=0 And WorksheetFunction.CountA(WS(nm).Rows(2))=0 Then MsgBox "No matching records to export.",vbInformation:Exit Sub
    End If
    p=Application.GetSaveAsFilename(InitialFileName:=suggested)
    If VarType(p)=vbBoolean Then Exit Sub
    If LCase$(Right$(CStr(p),5))<>".xlsx" Then p=CStr(p) & ".xlsx"
    On Error GoTo fail
    If Len(Dir$(CStr(p)))>0 Then MsgBox "Choose a new filename to preserve existing files.",vbExclamation:Exit Sub
    WS(nm).Visible=xlSheetVisible:WS(nm).Copy:Set w=ActiveWorkbook
    w.SaveAs Filename:=CStr(p),FileFormat:=xlOpenXMLWorkbook:w.Close False
    WS("Studio").Activate:HideInternal
    MsgBox "Export complete.",vbInformation
    Exit Sub
fail:
    On Error Resume Next
    If Not w Is Nothing Then w.Close False
    WS("Studio").Activate:HideInternal
    MsgBox "Export failed.",vbExclamation
End Sub
Private Sub RenderGuide()
    Head "Guide",T("Quick guide", "4F7F 7528 6307 5357"),T("Work with your own data, without a fixed schema.", "4EE5 81EA 5DF1 7684 8CC7 6599 5206 6790 FF0C 4E0D 9650 5236 56FA 5B9A 6B04 4F4D 3002")
    Panel "Guide",215,100,890,450
    TextAt "G1",T("1  Add an Excel or CSV file", "0031 0020 0020 532F 5165 0020 0045 0078 0063 0065 006C 0020 6216 0020 0043 0053 0056 0020 6A94 6848"),240,130,810,26,18,COL_INK,True
    TextAt "G1b",T("Multiple file worksheets are separate datasets. Originals are read-only.", "591A 4EFD 5DE5 4F5C 8868 53EF 7368 7ACB 5206 6790 FF0C 539F 59CB 6587 4EF6 53EA 8B80 3002"),240,165,810,24,12,COL_SUB
    TextAt "G2",T("2  Review detected fields", "0032 0020 0020 78BA 8A8D 8FA8 8B58 7684 6B04 4F4D"),240,220,810,26,18,COL_INK,True
    TextAt "G2b",T("Check header row and types; correct any inaccurate guess.", "78BA 8A8D 8868 982D 4F4D 7F6E 8207 985E 578B FF0C 5FC5 8981 6642 81EA 884C 8ABF 6574 3002"),240,255,810,24,12,COL_SUB
    TextAt "G3",T("3  Filter and analyse", "0033 0020 0020 7BE9 9078 8207 5206 6790"),240,310,810,26,18,COL_INK,True
    TextAt "G3b",T("Select fields and measures. Count is the safe default; sums are explicit.", "9078 64C7 6B04 4F4D 548C 6307 6A19 3002 9810 8A2D 8A08 6578 FF0C 52A0 7E3D 9700 8981 81EA 884C 6307 5B9A 3002"),240,345,810,24,12,COL_SUB
    TextAt "G4",T("4  Export the report or detail workbook", "0034 0020 0020 532F 51FA 5831 8868 6216 660E 7D30"),240,400,810,26,18,COL_INK,True
    TextAt "Limit",T("Each table: up to 50,000 rows and 128 columns. Datasets are not automatically joined.", "6BCF 8868 6700 591A 4E94 842C 5217 53CA 4E00 767E 4E8C 5341 516B 6B04 FF1B 4E0D 540C 8CC7 6599 96C6 4E0D 6703 81EA 52D5 95DC 806F 3002"),240,452,810,32,11,COL_SUB
End Sub

Private Sub BlankWorkspace()
    Dim i As Long
    For i=1 To SetCount()
        If Exists(SheetName(i)) Then WS(SheetName(i)).Cells.Clear
    Next i
    WS(META).Range("A4:F40").ClearContents:WS(META).Range("B1").Value2=0
    WS(CONFIG).Range("B2").Value2=0
    WS("Filtered Data").Cells.Clear:WS("Report Data").Cells.Clear
    activeSet=0:ResetFilterState:LoadActive:Render "Sources"
End Sub
Public Sub StudioReleaseBlank()
    If InStr(1,ThisWorkbook.Name,"WORKING",vbTextCompare)=0 Then Exit Sub
    Call EnsureStructure:BlankWorkspace:WS(CONFIG).Range("B1").Value2="EN":lang=False
    If Exists("QA V5") Then WS("QA V5").Cells.Clear
    If Exists("QA V6") Then WS("QA V6").Cells.Clear
    Call StartPage:Render "Sources":ThisWorkbook.Save
End Sub
Private Sub AssertTest(ByVal label As String,ByVal ok As Boolean,Optional ByVal evidence As String="")
    testN=testN+1:If Not ok Then testFail=testFail+1
    testLog.Cells(testN+1,1).Resize(1,3).Value=Array(label,IIf(ok,"PASS","FAIL"),evidence)
End Sub

Private Function V6HeaderText(ByVal n As String) As String
    V6HeaderText = LCase$(Trim$(Replace(Replace(n, "_", " "), "-", " ")))
End Function
Private Function V6Additive(ByVal n As String) As Boolean
    n=V6HeaderText(n)
    If InStr(n,"%")>0 Or InStr(n,"rate")>0 Or InStr(n,"ratio")>0 Or InStr(n,"price")>0 Or InStr(n,"margin")>0 Or InStr(n,"average")>0 Or InStr(n,"balance")>0 Or InStr(n,"percent")>0 Or InStr(n,Z("6BD4 7387"))>0 Or InStr(n,Z("55AE 50F9"))>0 Or InStr(n,Z("767E 5206 6BD4"))>0 Then Exit Function
    V6Additive=(InStr(n,"revenue")>0 Or InStr(n,"amount")>0 Or n="sales" Or InStr(n,"quantity")>0 Or n="units" Or n="cost" Or n="expense" Or InStr(n,"spend")>0 Or InStr(n,Z("91D1 984D"))>0 Or InStr(n,Z("6536 5165"))>0 Or InStr(n,Z("6578 91CF"))>0 Or InStr(n,Z("652F 51FA"))>0 Or InStr(n,Z("92B7 552E 984D"))>0)
End Function
Private Function V6NumericRank(ByVal n As String) As Long
    n=V6HeaderText(n)
    If InStr(n,"revenue")>0 Or InStr(n,"amount")>0 Or n="sales" Or InStr(n,Z("91D1 984D"))>0 Or InStr(n,Z("6536 5165"))>0 Then
        V6NumericRank=100
    ElseIf V6Additive(n) Then
        V6NumericRank=80
    ElseIf InStr(n,"score")>0 Or InStr(n,"rating")>0 Or InStr(n,Z("5206 6578"))>0 Then
        V6NumericRank=70
    Else
        V6NumericRank=20
    End If
End Function
Private Function V6Cardinality(ByVal c As Long, Optional ByVal cap As Long=201) As Long
    Dim gr As Collection, r As Long, k As String
    Set gr=New Collection
    For r=1 To nr
        If Not EmptyValue(data(r,c)) Then
            k=CellText(data(r,c))
            On Error Resume Next
            gr.Add 1,"K" & k
            Err.Clear
            On Error GoTo 0
            If gr.Count>=cap Then Exit For
        End If
    Next r
    V6Cardinality=gr.Count
End Function
Private Sub V6Auto()
    Dim i As Long, rank As Long, best As Long, n As Long, catRank As Long, cr As Long
    dateCol6=0:category6=0:metricCol=0:metricOp="Count":groupCol=0:detailCol6=0:detailKey6=""
    For i=1 To nc
        Select Case types(i)
        Case "Date"
            If dateCol6=0 Then dateCol6=i
        Case "Category"
            n=V6Cardinality(i)
            If n>=2 And n<=200 Then
                cr=10
                If InStr(V6HeaderText(fields(i)),"category")>0 Or InStr(fields(i),Z("985E 5225"))>0 Then cr=60
                If InStr(V6HeaderText(fields(i)),"class")>0 Then cr=70
                If InStr(V6HeaderText(fields(i)),"region")>0 Or InStr(fields(i),Z("5730 5340"))>0 Then cr=90
                If cr>catRank Then category6=i:catRank=cr
            End If
        Case "Number"
            rank=V6NumericRank(fields(i))
            If rank>best Then metricCol=i:best=rank
        End Select
    Next i
    If metricCol>0 Then
        metricOp="Average"
        If V6Additive(fields(metricCol)) Then metricOp="Sum"
    End If
    groupCol=category6
    If groupCol=0 Then groupCol=dateCol6
End Sub
Private Function V6N(ByVal x As Double) As String
    If Abs(x)>=1000000000# Then V6N=Format$(x/1000000000#,"0.00") & "B":Exit Function
    If Abs(x)>=1000000# Then V6N=Format$(x/1000000#,"0.00") & "M":Exit Function
    If Abs(x-Fix(x))<0.000000001 Then V6N=Format$(x,"#,##0") Else V6N=Format$(x,"#,##0.00")
End Function
Private Function V6Axis(ByVal v As Double) As String
    If Abs(v)>=1000000# Then V6Axis=Format$(v/1000000#,"0.0") & "M":Exit Function
    If Abs(v)>=1000# Then V6Axis=Format$(v/1000#,"0.0") & "k":Exit Function
    V6Axis=V6N(v)
End Function
Private Function V6Op(ByVal a As String) As String
    Select Case a
    Case "Sum": V6Op=T("Sum","7E3D 548C")
    Case "Average":V6Op=T("Average","5E73 5747")
    Case "Min":V6Op=T("Minimum","6700 5C0F")
    Case "Max":V6Op=T("Maximum","6700 5927")
    Case Else:V6Op=T("Count","7B46 6578")
    End Select
End Function
Private Function V6MetricName() As String
    V6MetricName=T("Record count","7D00 9304 7B46 6578")
    If metricCol>0 Then V6MetricName=V6Op(metricOp) & ": " & fields(metricCol)
End Function
Private Function V6DatasetName() As String
    If activeSet<1 Then Exit Function
    V6DatasetName=CStr(WS(META).Cells(activeSet+3,2).Value2) & " / " & CStr(WS(META).Cells(activeSet+3,3).Value2)
End Function
Private Sub V6Head(ByVal source As Boolean)
    Dim sh As Shape
    CleanSurface
    Set sh=SShape("Top",0,0,1120,49,COL_WHITE)
    Set sh=SShape("Mark",25,8,33,33,COL_BLUE,True)
    Set sh=SShape("Mark1",32,26,4,9,COL_WHITE,True)
    Set sh=SShape("Mark2",38,20,4,15,COL_WHITE,True)
    Set sh=SShape("Mark3",44,14,4,21,COL_WHITE,True)
    TextAt "Brand","Data Studio",67,5,220,23,16,COL_INK,True
    TextAt "BrandSub","EXCEL VBA",68,27,220,14,8,COL_SUB,True
    Btn "NavSource",T("Data sources","8CC7 6599 4F86 6E90"),440,8,128,33,"StudioSources",False,source
    Btn "NavReport",T("Analysis","5206 6790 5DE5 4F5C 53F0"),575,8,128,33,IIf(dataOK,"StudioReport",""),False,Not source
    Btn "Lang",IIf(lang,"EN",Z("7E41 4E2D")),950,8,66,33,"StudioLanguage"
    Btn "BackToStart",T("Exit","9000 51FA"),1024,8,71,33,"StudioBack"
End Sub
Private Sub V6Kpi(ByVal nm As String,ByVal title As String,ByVal value As String,ByVal subttl As String,ByVal x As Double,Optional ByVal primary As Boolean=False)
    Panel nm & "P",x,222,256,89
    TextAt nm & "L",Left$(title,30),x+14,232,228,18,11,COL_SUB,True
    TextAt nm & "V",Left$(value,24),x+14,251,228,34,25,IIf(primary,COL_BLUE,COL_INK),True
    TextAt nm & "S",Left$(subttl,43),x+14,286,228,16,10,COL_SUB
End Sub
Private Sub V6Preview(ByVal x As Double,ByVal y As Double,ByVal wid As Double,ByVal maxC As Long,ByVal maxR As Long,ByVal filtered As Boolean,Optional ByVal drill As Boolean=False)
    Dim r As Long,c As Long,cw As Double,shown As Long,ok As Boolean
    Dim sh As Shape
    If Not dataOK Then Exit Sub
    maxC=WorksheetFunction.Min(maxC,nc):cw=wid/maxC
    For c=1 To maxC
        TextAt "V6PH" & c,Left$(fields(c),22),x+(c-1)*cw+7,y,cw-10,18,11,COL_INK,True
        If Not drill Then TextAt "V6PT" & c,types(c),x+(c-1)*cw+7,y+20,cw-10,14,9,COL_BLUE
    Next c
    For r=1 To nr
        ok=True
        If filtered Then ok=Passes(r)
        If drill And ok Then ok=V6DetailPass(r)
        If ok Then
            shown=shown+1
            If shown Mod 2=0 Then Set sh=SShape("V6Row" & shown,x,y+38+(shown-1)*25,wid,24,RGB(247,249,252),True)
            For c=1 To maxC
                TextAt "V6Data" & shown & "_" & c,Left$(DisplayCell(r,c),24),x+(c-1)*cw+7,y+40+(shown-1)*25,cw-10,21,10.5,COL_INK
            Next c
            If shown>=maxR Then Exit For
        End If
    Next r
End Sub
Private Sub V6Sources()
    Dim i As Long,miss As Long,warn As Long,typ As String
    V6Head True
    TextAt "Title",T("Your data","4F60 7684 8CC7 6599"),26,62,810,37,27,COL_INK,True
    TextAt "Subtitle",T("Import one or more tabular Excel / CSV files.","532F 5165 4E00 4EFD 6216 591A 4EFD 0020 0045 0078 0063 0065 006C 0020 6216 0020 0043 0053 0056 0020 8868 683C 3002"),28,103,800,20,12,COL_SUB
    Btn "Add",T("Add file","532F 5165 6A94 6848"),922,74,173,36,"StudioImport",True
    Panel "Dataset",25,139,1070,89
    If Not dataOK Then
        TextAt "NoData",T("No data imported","5C1A 672A 532F 5165 8CC7 6599"),45,155,830,30,19,COL_INK,True
        TextAt "NoData2",T("Add a file to enable analysis. Original files are unchanged.","532F 5165 6A94 6848 5F8C 5373 53EF 5206 6790 FF0C 539F 59CB 8CC7 6599 4E0D 6703 88AB 4FEE 6539 3002"),45,191,1000,22,12,COL_SUB
        Panel "Preview",25,249,1070,327
        TextAt "EmptyPreview",T("Preview appears after import.","532F 5165 5F8C 986F 793A 8CC7 6599 9810 89BD 3002"),45,270,950,28,16,COL_SUB
        Btn "StartAnalysis",T("Start analysis","958B 59CB 5206 6790"),925,606,170,35,""
        Exit Sub
    End If
    TextAt "ActiveLabel",Left$(V6DatasetName(),86),45,151,750,29,18,COL_INK,True
    TextAt "Stats",Format$(nr,"#,##0") & T(" records","0020 7B46 7D00 9304") & "  |  " & nc & T(" fields","0020 500B 6B04 4F4D") & "   |   " & SetCount() & T(" datasets","0020 4EFD 8CC7 6599 96C6"),45,183,720,23,12,COL_SUB
    Btn "PickDataset",T("Switch dataset","5207 63DB 8CC7 6599 96C6"),746,162,165,36,"StudioPickDataset"
    Btn "StartAnalysis",T("Start analysis","958B 59CB 5206 6790"),923,162,153,36,"StudioReport",True
    Panel "Preview",25,242,1070,261
    TextAt "PreviewTitle",T("Data preview","8CC7 6599 9810 89BD"),44,253,660,27,17,COL_INK,True
    TextAt "HeaderLabel",T("Header row: ","8868 982D 5217 FF1A") & WS(META).Cells(activeSet+3,4).Value2,44,281,280,19,10,COL_SUB
    Btn "HeaderBack","-1",328,270,50,26,"StudioHeaderBack"
    Btn "HeaderNext","+1",385,270,50,26,"StudioHeaderNext"
    Btn "Review",T("Review fields","6AA2 67E5 6B04 4F4D"),925,256,151,32,"StudioFields"
    V6Preview 43,307,1034,6,5,False
    Panel "Quality",25,517,1070,113
    For i=1 To nc
        miss=miss+missingCounts(i)
        If types(i)="Text" Or types(i)="Empty" Then warn=warn+1
    Next i
    TextAt "QualityTitle",T("Data quality","8CC7 6599 54C1 8CEA"),45,527,390,25,17,COL_INK,True
    TextAt "Quality1",Format$(miss,"#,##0") & T(" missing / error cells","0020 500B 7F3A 5931 6216 932F 8AA4 7684 5132 5B58 683C"),46,563,400,24,12,IIf(miss=0,COL_GREEN,COL_INK),True
    TextAt "Quality2",warn & T(" text or empty fields","0020 500B 6587 5B57 6216 7A7A 6B04 4F4D"),455,563,310,24,12,COL_SUB
    TextAt "Quality3",T("Source protected","539F 59CB 8CC7 6599 5DF2 4FDD 8B77"),775,563,300,24,12,COL_GREEN,True
    TextAt "QualityNote",T("Check field types or header if the suggestion is wrong.","5982 8FA8 8A8D 4E0D 6E96 78BA FF0C 53EF 624B 52D5 8ABF 6574 6B04 4F4D 985E 578B 53CA 8868 982D 3002"),45,599,1000,20,11,COL_SUB
    TextAt "Footer","Allen Su  |  Data Studio",26,649,800,20,10,COL_SUB
End Sub
Private Sub V6Stats()
    Dim r As Long,x As Double,ok As Boolean
    matched=0:valN6=0:sum6=0:min6=0:max6=0
    For r=1 To nr
        If Passes(r) Then
            matched=matched+1
            If metricCol=0 Then
                x=1:ok=True
            Else
                ok=NumericValue(data(r,metricCol),x)
            End If
            If ok Then
                If valN6=0 Then min6=x:max6=x
                valN6=valN6+1:sum6=sum6+x
                If x<min6 Then min6=x
                If x>max6 Then max6=x
            End If
        End If
    Next r
End Sub
Private Function V6DateKey(ByVal c As Long,ByVal r As Long,ByVal yearly As Boolean) As String
    Dim x As Double
    If DateNumber(data(r,c),x,True) Then
        If yearly Then V6DateKey=Format$(CDate(x),"yyyy") Else V6DateKey=Format$(CDate(x),"yyyy-mm")
    End If
End Function
Private Sub V6Aggregate(ByVal g As Long,ByVal hist As Boolean,ByRef names() As String,ByRef values() As Double,ByRef cnt() As Long,ByRef n As Long)
    Dim gr As Collection,tot() As Double,lo() As Double,hi() As Double,r As Long,k As Long,i As Long,j As Long
    Dim key As String,x As Double,z As Double,a As Double,bin As Long,width As Double,good As Boolean,byDate As Boolean,yearly As Boolean,dl As Double,dh As Double
    Dim tmp As String,tmpV As Double,tmpC As Long
    n=0:ReDim names(1 To WorksheetFunction.Max(5,nr)):ReDim values(1 To WorksheetFunction.Max(5,nr)):ReDim cnt(1 To WorksheetFunction.Max(5,nr))
    ReDim tot(1 To WorksheetFunction.Max(5,nr)):ReDim lo(1 To WorksheetFunction.Max(5,nr)):ReDim hi(1 To WorksheetFunction.Max(5,nr))
    If matched=0 Then Exit Sub
    If hist Then
        If metricCol=0 Or valN6=0 Then Exit Sub
        If min6=max6 Then
            n=1:names(1)=V6N(min6):values(1)=valN6:cnt(1)=valN6:Exit Sub
        End If
        width=(max6-min6)/5
        If width<=0 Then Exit Sub
        n=5
        For i=1 To 5
            names(i)=V6N(min6+(i-1)*width) & " - " & V6N(min6+i*width)
        Next i
        For r=1 To nr
            If Passes(r) Then
                If NumericValue(data(r,metricCol),x) Then
                    bin=Int((x-min6)/width)+1
                    If bin>5 Then bin=5
                    If bin<1 Then bin=1
                    cnt(bin)=cnt(bin)+1:values(bin)=values(bin)+1
                End If
            End If
        Next r
        Exit Sub
    End If
    If g=0 Then Exit Sub
    byDate=(types(g)="Date")
    If byDate Then
        For r=1 To nr
            If Passes(r) Then
                If DateNumber(data(r,g),z,True) Then
                    If dl=0 Or z<dl Then dl=z
                    If z>dh Then dh=z
                End If
            End If
        Next r
        If dl=0 Then Exit Sub
        yearly=(DateDiff("m",CDate(dl),CDate(dh))>60)
    End If
    Set gr=New Collection
    For r=1 To nr
        If Passes(r) Then
            If metricCol=0 Then x=1:good=True Else good=NumericValue(data(r,metricCol),x)
            If good Then
                If byDate Then key=V6DateKey(g,r,yearly) Else key=CellText(data(r,g))
                If Len(key)>0 Then
                    k=0
                    On Error Resume Next
                    k=CLng(gr("K" & key)):Err.Clear
                    On Error GoTo 0
                    If k=0 Then n=n+1:k=n:gr.Add k,"K" & key:names(k)=key
                    If cnt(k)=0 Then lo(k)=x:hi(k)=x
                    cnt(k)=cnt(k)+1:tot(k)=tot(k)+x
                    If x<lo(k) Then lo(k)=x
                    If x>hi(k) Then hi(k)=x
                End If
            End If
        End If
    Next r
    For i=1 To n
        Select Case metricOp
        Case "Average":values(i)=tot(i)/cnt(i)
        Case "Min":values(i)=lo(i)
        Case "Max":values(i)=hi(i)
        Case Else:values(i)=tot(i)
        End Select
    Next i
    ' Small categorical groups sort by metric, dates chronologically.
    For i=2 To n
        tmp=names(i):tmpV=values(i):tmpC=cnt(i):j=i-1
        Do While j>=1
            If byDate Then
                If StrComp(names(j),tmp,vbTextCompare)<=0 Then Exit Do
            Else
                If values(j)>=tmpV Then Exit Do
            End If
            names(j+1)=names(j):values(j+1)=values(j):cnt(j+1)=cnt(j):j=j-1
        Loop
        names(j+1)=tmp:values(j+1)=tmpV:cnt(j+1)=tmpC
    Next i
End Sub
Private Sub V6Prepare()
    V6Stats
    gN6=0:tN6=0:hist6=False:gField6=0:tField6=0
    If groupCol>0 Then
        If types(groupCol)="Date" Then
            tField6=groupCol:gField6=category6
        ElseIf types(groupCol)="Category" Then
            gField6=groupCol:tField6=dateCol6
        End If
    Else
        tField6=dateCol6
    End If
    If gField6>0 Then V6Aggregate gField6,False,gNames6,gValues6,gCounts6,gN6
    If tField6>0 Then V6Aggregate tField6,False,tNames6,tValues6,tCounts6,tN6
    If tN6<2 And metricCol>0 And valN6>1 Then
        hist6=True
        V6Aggregate 0,True,tNames6,tValues6,tCounts6,tN6
    End If
    If gN6<2 And tN6=0 And matched>0 And metricCol=0 And dateCol6=0 And groupCol=0 Then
        gN6=0
    End If
End Sub
Private Sub V6RectBar(ByVal name As String,ByVal x As Double,ByVal y As Double,ByVal w As Double,ByVal h As Double,ByVal col As Long,Optional ByVal action As String="")
    Dim sh As Shape
    If w<1 Then w=1
    Set sh=SShape(name,x,y,w,h,col,True)
    If Len(action)>0 Then sh.OnAction=OwnMacro(action)
End Sub
Private Sub V6Line(ByVal name As String,ByVal x1 As Double,ByVal y1 As Double,ByVal x2 As Double,ByVal y2 As Double,ByVal col As Long,ByVal weight As Double)
    Dim sh As Shape
    Set sh=WS("Studio").Shapes.AddLine(x1,y1,x2,y2):sh.Name=name
    sh.Line.ForeColor.RGB=col:sh.Line.Weight=weight
End Sub
Private Sub V6Bars(ByVal x As Double,ByVal y As Double,ByVal w As Double,ByVal h As Double)
    Dim i As Long,n As Long,minV As Double,maxV As Double,span As Double,zero As Double,xv As Double,bx As Double,bw As Double,yy As Double,stepY As Double
    Dim caption As String
    Panel "GroupPanel",x,y,w,h
    If gField6>0 Then caption=T("By ","6309 0020") & fields(gField6) Else caption=T("Category comparison","5206 985E 6BD4 8F03")
    TextAt "GroupTitle",Left$(caption,32),x+14,y+11,w-141,27,16,COL_INK,True
    Btn "GroupSelect",T("Group","5206 7D44"),x+w-108,y+12,94,29,"StudioPickGroup",False,True
    If gN6<1 Then
        TextAt "NoGroup",T("No comparable category yet.","6C92 6709 9069 5408 6BD4 8F03 7684 5206 985E 3002"),x+15,y+90,w-30,32,13,COL_SUB
        Exit Sub
    End If
    TextAt "GroupHint",T("Ranked by selected measure","6309 6240 9078 6307 6A19 6392 540D"),x+15,y+40,w-30,17,10,COL_SUB
    n=WorksheetFunction.Min(6,gN6):minV=0:maxV=0
    For i=1 To n
        If gValues6(i)>maxV Then maxV=gValues6(i)
        If gValues6(i)<minV Then minV=gValues6(i)
    Next i
    span=maxV-minV:If span=0 Then span=1
    bx=x+142:bw=w-250:zero=bx+(0-minV)/span*bw
    stepY=WorksheetFunction.Min(32,(h-96)/n)
    V6Line "Zero",zero,y+68,zero,y+68+stepY*n,RGB(223,229,236),0.65
    For i=1 To n
        yy=y+67+(i-1)*stepY
        TextAt "GroupLabel" & i,Left$(gNames6(i),20),x+15,yy,123,23,11,COL_INK,True
        xv=bx+(gValues6(i)-minV)/span*bw
        V6RectBar "GroupBar_" & i,WorksheetFunction.Min(zero,xv),yy+4,Abs(xv-zero),16,IIf(i=1,COL_BLUE,RGB(132,181,245)),"V6Drill"
        TextAt "GroupValue" & i,V6N(gValues6(i)),x+w-99,yy,85,22,11,COL_INK,True
        WS("Studio").Shapes("GroupLabel" & i).OnAction=OwnMacro("V6Drill")
        WS("Studio").Shapes("GroupLabel" & i).AlternativeText=CStr(i)
    Next i
    TextAt "GroupTip",T("Click a bar to inspect records","9EDE 64CA 5716 689D 67E5 770B 5C0D 61C9 7D00 9304") & IIf(gN6>n,"  |  Top " & n & " / " & gN6,""),x+15,y+h-24,w-30,16,10,COL_BLUE
End Sub
Private Sub V6Trend(ByVal x As Double,ByVal y As Double,ByVal w As Double,ByVal h As Double)
    Dim n As Long,i As Long,j As Long,lo As Double,hi As Double,span As Double,l As Double,b As Double,tw As Double,th As Double,px As Double,py As Double,xp As Double,yp As Double,zero As Double
    Dim label As String,sh As Shape
    Panel "TrendPanel",x,y,w,h
    label=T("Trend","6642 9593 8DA8 52E2")
    If hist6 Then label=T("Distribution","6578 503C 5206 5E03")
    If Not hist6 And tField6>0 Then label=T("Trend: ","8DA8 52E2 FF1A") & fields(tField6)
    TextAt "TrendTitle",Left$(label,35),x+14,y+11,w-180,27,16,COL_INK,True
    Btn "MetricSelect",Left$(V6MetricName(),30),x+w-200,y+12,186,29,"StudioPickMetric",False,True
    If tN6=0 Then
        TextAt "NoTrend",T("No meaningful trend or distribution for these fields.","6C92 6709 9069 5408 7684 6642 9593 8DA8 52E2 6216 6578 503C 5206 5E03 3002"),x+15,y+93,w-28,32,13,COL_SUB
        Exit Sub
    End If
    n=WorksheetFunction.Min(tN6,12)
    If hist6 Then
        TextAt "TrendHint",T("Count per interval (valid numeric values)","5404 6578 503C 5340 9593 7684 7D00 9304 7B46 6578"),x+15,y+40,w-28,18,10,COL_SUB
    Else
        TextAt "TrendHint",T("Observed periods; first/last may be partial","53EA 986F 793A 6709 8CC7 6599 7684 671F 9593 FF0C 4E0D 586B 88DC 865B 5047 6578 503C") & IIf(tN6>12,"  |  " & T("last 12","6700 8FD1 0020 0031 0032 0020 671F"),""),x+15,y+40,w-28,18,10,COL_SUB
    End If
    lo=0:hi=0
    For i=tN6-n+1 To tN6
        If tValues6(i)>hi Then hi=tValues6(i)
        If tValues6(i)<lo Then lo=tValues6(i)
    Next i
    span=hi-lo:If span=0 Then span=1
    l=x+76:b=y+h-44:tw=w-114:th=h-118
    zero=b-(0-lo)/span*th
    For j=0 To 4
        py=b-th*j/4
        V6Line "Grid" & j,l,py,l+tw,py,RGB(230,234,240),0.65
        TextAt "Axis" & j,V6Axis(lo+span*j/4),x+12,py-7,59,14,9,COL_SUB
    Next j
    xp=0:yp=0
    For i=1 To n
        j=tN6-n+i
        If n=1 Then px=l+tw/2 Else px=l+20+(tw-40)*(i-1)/(n-1)
        py=b-(tValues6(j)-lo)/span*th
        If hist6 Then
            px=l+tw*(i-0.5)/n
            V6RectBar "Hist" & i,px-tw/n*0.32,WorksheetFunction.Min(py,zero),tw/n*0.64,Abs(py-zero),COL_BLUE
        Else
            If i>1 Then V6Line "TrendSegment" & i,xp,yp,px,py,COL_BLUE,2.3
            Set sh=SShape("Dot" & i,px-3,py-3,6,6,COL_WHITE,True,COL_BLUE)
        End If
        If n<=8 Then TextAt "TrendVal" & i,V6N(tValues6(j)),px-20,WorksheetFunction.Max(y+58,py-19),75,16,10,COL_INK,True
        If n<=6 Or i=1 Or i=n Or i Mod 2=0 Then TextAt "TrendLabel" & i,Left$(tNames6(j),16),px-IIf(hist6,tw/n*0.35,24),b+7,IIf(hist6,tw/n*0.88,65),19,9,COL_SUB
        xp=px:yp=py
    Next i
End Sub
Private Sub V6Dashboard()
    Dim i As Long,n As Long,c As Long,chipW As Long,summary As String,title As String,primary As String,validDesc As String,first As Long
    Dim seen As Long,categoryCount As Long,filterCount As Long
    V6Prepare
    V6Head False
    TextAt "Title",T("Analysis","5206 6790 5DE5 4F5C 53F0"),25,60,740,36,27,COL_INK,True
    TextAt "Subtitle",Left$(V6DatasetName(),100),27,100,745,19,12,COL_SUB
    Btn "SwitchDataset",T("Switch dataset","5207 63DB 8CC7 6599 96C6"),757,74,159,35,"StudioPickDataset"
    Btn "Export",T("Export report","532F 51FA 5831 8868"),925,74,170,35,"StudioExportReport",True
    Panel "FilterPanel",25,137,1070,72
    chipW=205
    ' Active filters take priority so hidden conditions cannot silently disappear.
    For i=1 To nc
        If filterEnabled(i) Then
            filterCount=filterCount+1
            If n<4 Then
                n=n+1:Btn "V6F_" & i,Left$(fields(i) & ": " & FilterSummary(i),34),38+(n-1)*chipW,149,197,36,"V6QuickFilter",False,True
            End If
        End If
    Next i
    Dim p6 As Long, fType As String
    For p6=1 To 4
        Select Case p6
        Case 1:fType="Date"
        Case 2:fType="Category"
        Case 3:fType="Number"
        Case 4:fType="Identifier"
        End Select
        For i=1 To nc
            If n>=4 Then Exit For
            If Not filterEnabled(i) And types(i)=fType Then
                n=n+1:Btn "V6F_" & i,Left$(fields(i) & ": " & T("All","5168 90E8"),34),38+(n-1)*chipW,149,197,36,"V6QuickFilter"
            End If
        Next i
    Next p6
    Btn "AddFilter",T("+ Filter","FF0B 0020 7BE9 9078"),867,149,102,36,"StudioFilterField",False,True
    Btn "ClearFilters",T("Clear","6E05 9664"),978,149,103,36,"StudioClearFilters"
    TextAt "FilterStatus",Format$(matched,"#,##0") & " / " & Format$(nr,"#,##0") & T(" records","0020 7B46 7D00 9304") & "  |  " & filterCount & T(" active filters","0020 500B 7BE9 9078 689D 4EF6") & IIf(filterCount>4,"  (" & T("more in Filter menu","5176 9918 898B 7BE9 9078 9078 55AE") & ")",""),39,188,1037,15,10,COL_GREEN,True
    If metricCol>0 And valN6>0 Then
        primary=V6N(sum6/valN6)
        Select Case metricOp
        Case "Sum":primary=V6N(sum6)
        Case "Min":primary=V6N(min6)
        Case "Max":primary=V6N(max6)
        End Select
        V6Kpi "K1",V6MetricName(),primary,T("Valid values: ","6709 6548 503C FF1A") & valN6,25,True
        V6Kpi "K2",T("Matching records","7B26 5408 689D 4EF6"),Format$(matched,"#,##0"),Format$(matched/nr,"0.0%") & T(" of dataset","0020 7684 8CC7 6599"),296
        If metricOp="Sum" Then
            Dim second6 As Long, sValue As Double, sRows As Long, xv6 As Double, rr6 As Long
            second6=0
            For i=1 To nc
                If i<>metricCol And types(i)="Number" Then
                    If InStr(V6HeaderText(fields(i)),"quantity")>0 Or V6HeaderText(fields(i))="units" Or InStr(fields(i),Z("6578 91CF"))>0 Then second6=i:Exit For
                End If
            Next i
            If second6>0 Then
                For rr6=1 To nr
                    If Passes(rr6) Then
                        If NumericValue(data(rr6,second6),xv6) Then sValue=sValue+xv6:sRows=sRows+1
                    End If
                Next rr6
                If sRows>0 Then
                    V6Kpi "K3",T("Sum: ","7E3D 548C FF1A") & fields(second6),V6N(sValue),T("Valid values: ","6709 6548 503C FF1A") & sRows,567
                Else
                    V6Kpi "K3",T("Maximum","6700 5927 503C"),V6N(max6),Left$(fields(metricCol),35),567
                End If
            Else
                V6Kpi "K3",T("Maximum","6700 5927 503C"),V6N(max6),Left$(fields(metricCol),35),567
            End If
            V6Kpi "K4",T("Average: ","5E73 5747 FF1A") & fields(metricCol),V6N(sum6/valN6),T("Per valid record","6BCF 7B46 6709 6548 7D00 9304"),838
        Else
            V6Kpi "K3",T("Minimum","6700 5C0F 503C"),V6N(min6),Left$(fields(metricCol),35),567
            V6Kpi "K4",T("Maximum","6700 5927 503C"),V6N(max6),Left$(fields(metricCol),35),838
        End If
    Else
        V6Kpi "K1",T("Matching records","7B26 5408 689D 4EF6"),Format$(matched,"#,##0"),Format$(matched/nr,"0.0%") & T(" of dataset","0020 7684 8CC7 6599"),25,True
        V6Kpi "K2",T("Total records","7E3D 7D00 9304"),Format$(nr,"#,##0"),T("Source rows","4F86 6E90 8CC7 6599 5217"),296
        V6Kpi "K3",T("Fields","6B04 4F4D"),CStr(nc),T("Detected in source","5DF2 8FA8 8A8D 6B04 4F4D"),567
        V6Kpi "K4",T("Numeric valid values","6709 6548 6578 503C"),IIf(metricCol=0,"-",CStr(valN6)),T("Select measure if available","53EF 9078 64C7 9069 7528 7684 6307 6A19"),838
    End If
    If matched=0 Then
        Panel "NoDataPanel",25,327,1070,245
        TextAt "NoMatch",T("No records match the active filters.","6C92 6709 7B26 5408 7BE9 9078 689D 4EF6 7684 7D00 9304 3002"),48,400,1010,40,18,COL_INK,True
        Btn "NoMatchReset",T("Clear filters","6E05 9664 7BE9 9078"),48,462,170,34,"StudioClearFilters",True
    ElseIf tN6>0 And gN6>0 Then
        V6Trend 25,327,585,247
        V6Bars 625,327,470,247
    ElseIf gN6>0 Then
        V6Bars 25,327,1070,247
        Btn "OnlyMetric",Left$(V6MetricName(),34),700,339,230,29,"StudioPickMetric",False,True
    ElseIf tN6>0 Then
        V6Trend 25,327,1070,247
        Btn "OnlyGroup",T("Group","5206 7D44"),790,339,99,29,"StudioPickGroup"
    Else
        Panel "TableOnly",25,327,1070,247
        TextAt "TableTitle",T("Record preview","7D00 9304 9810 89BD"),45,337,670,28,17,COL_INK,True
        Btn "TableMetric",T("Choose measure","9078 64C7 6307 6A19"),895,338,180,29,"StudioPickMetric",False,True
        Btn "TableGroup",T("Group","5206 7D44"),768,338,115,29,"StudioPickGroup"
        V6Preview 44,378,1034,6,5,True
    End If
    Panel "Insights",25,587,1070,66
    TextAt "FindTitle",T("Key findings","91CD 9EDE 8CC7 8A0A"),42,594,180,22,15,COL_INK,True
    summary=T("No matching data.","6C92 6709 7B26 5408 689D 4EF6 7684 8CC7 6599 3002")
    If matched>0 Then
        If gN6>0 Then
            summary=Left$(gNames6(1),28) & "  |  " & V6MetricName() & " = " & V6N(gValues6(1))
        ElseIf metricCol>0 And valN6>0 Then
            summary=T("Mean: ","5E73 5747 FF1A") & V6N(sum6/valN6) & "  |  " & T("Range: ","7BC4 570D FF1A") & V6N(min6) & " - " & V6N(max6)
        Else
            summary=T("Records available for search and export.","53EF 641C 5C0B 53CA 532F 51FA 7B26 5408 689D 4EF6 7684 7D00 9304 3002")
        End If
        If metricCol>0 And valN6<matched Then summary=summary & "  |  " & (matched-valN6) & T(" invalid/missing values excluded","0020 500B 7121 6548 6216 7F3A 5931 503C 5DF2 6392 9664")
    End If
    TextAt "FindText",Left$(summary,115),42,620,803,22,11,COL_SUB
    Btn "Details",T("View ","67E5 770B 0020") & matched & T(" records","0020 7B46 660E 7D30"),872,601,207,37,"StudioDetails",False,True
    TextAt "Footer","Allen Su  |  Data Studio",26,665,830,17,10,COL_SUB
End Sub
Public Sub V6QuickFilter()
    Dim nm As String
    nm=CStr(Application.Caller)
    filterCol=CLng(Mid$(nm,5))
    If filterCol<1 Or filterCol>nc Then Exit Sub
    OpenFilterEditor
End Sub
Private Function V6DetailPass(ByVal r As Long) As Boolean
    V6DetailPass=Passes(r)
    If V6DetailPass And detailCol6>0 Then
        V6DetailPass=(StrComp(CellText(data(r,detailCol6)),detailKey6,vbTextCompare)=0)
    End If
End Function
Public Sub V6Drill()
    Dim nm As String,i As Long
    nm=CStr(Application.Caller)
    If InStr(nm,"GroupBar_")=1 Then i=CLng(Mid$(nm,10)) Else i=CLng(WS("Studio").Shapes(nm).AlternativeText)
    If i<1 Or i>gN6 Or gField6<1 Then Exit Sub
    detailCol6=gField6:detailKey6=gNames6(i)
    Render "Details"
End Sub
Public Sub V6CloseDetails()
    detailCol6=0:detailKey6=""
    Render "Report"
End Sub
Private Sub V6Details()
    Dim r As Long,n As Long,x As Double,ds As Double,vc As Long,sh As Shape,title As String
    V6Dashboard
    For r=1 To nr
        If V6DetailPass(r) Then
            n=n+1
            If metricCol>0 Then
                If NumericValue(data(r,metricCol),x) Then ds=ds+x:vc=vc+1
            End If
        End If
    Next r
    Set sh=SShape("DetailShade",0,49,1120,641,COL_INK)
    sh.Fill.Transparency=0.68
    Panel "Drawer",285,57,820,620
    title=T("Matching records","7B26 5408 689D 4EF6 7684 7D00 9304")
    If detailCol6>0 Then title=fields(detailCol6) & ": " & detailKey6
    TextAt "DrawerTitle",Left$(title,70),307,72,670,33,23,COL_INK,True
    Btn "CloseDrawer",T("Close","95DC 9589"),972,74,112,31,"V6CloseDetails"
    TextAt "DrawerCount",n & T(" records","0020 7B46 7D00 9304") & IIf(metricCol>0 And vc>0,"  |  " & T("Mean: ","5E73 5747 FF1A") & V6N(ds/WorksheetFunction.Max(vc,1)),""),307,110,760,24,13,COL_GREEN,True
    V6Preview 304,154,784,6,14,True,True
    TextAt "DrawerNote",T("Preview only; export includes all matching rows and columns.","756B 9762 70BA 9810 89BD FF1B 532F 51FA 5305 62EC 6240 6709 7B26 5408 689D 4EF6 7684 7D00 9304 53CA 6B04 4F4D 3002"),307,570,770,25,11,COL_SUB
    Btn "DrawerOpen",T("Open data sheet","958B 555F 8CC7 6599 8868"),704,617,180,33,"StudioOpenDetail"
    Btn "DrawerExport",T("Export details","532F 51FA 660E 7D30"),902,617,182,33,"StudioExportDetail",True
End Sub
Private Sub V6WriteReport()
    Dim w As Worksheet,i As Long,rr As Long
    Call V6Prepare:Set w=WS("Report Data"):w.Cells.Clear
    w.Columns("A").NumberFormat="@"
    w.Range("A1:C1").Value=Array("Measure","Value","Valid records")
    w.Range("A2:C2").Value=Array(V6MetricName(),IIf(metricCol=0,matched,IIf(metricOp="Sum",sum6,IIf(metricOp="Min",min6,IIf(metricOp="Max",max6,sum6/WorksheetFunction.Max(valN6,1))))),valN6)
    If metricCol>0 And valN6=0 Then w.Range("B2").ClearContents
    w.Range("A3:B3").Value=Array("Matched records",matched)
    w.Range("A4:B4").Value=Array("Source records",nr)
    w.Range("A5:B5").Value=Array("Dataset",V6DatasetName())
    w.Range("A6:B6").Value=Array("Valid numeric records",IIf(metricCol=0,0,valN6))
    rr=8
    For i=1 To nc
        If filterEnabled(i) Then w.Cells(rr,1).Value2=fields(i):w.Cells(rr,2).Value2=FilterSummary(i):rr=rr+1
    Next i
    w.Range("D1:F1").Value=Array("Category",V6MetricName(),"Valid records")
    For i=1 To gN6
        w.Cells(i+1,4).NumberFormat="@":w.Cells(i+1,4).Value2=gNames6(i):w.Cells(i+1,5).Value2=gValues6(i):w.Cells(i+1,6).Value2=gCounts6(i)
    Next i
    w.Range("H1:J1").Value=Array(IIf(hist6,"Interval","Period"),IIf(hist6,"Count",V6MetricName()),"Valid records")
    For i=1 To tN6
        w.Cells(i+1,8).NumberFormat="@":w.Cells(i+1,8).Value2=tNames6(i):w.Cells(i+1,9).Value2=tValues6(i):w.Cells(i+1,10).Value2=tCounts6(i)
    Next i
    w.Rows(1).Font.Bold=True:w.Rows(1).Interior.Color=COL_BLUE_LIGHT:w.Columns("A:J").AutoFit:w.Columns("E").NumberFormat="#,##0.00":w.Columns("I").NumberFormat="#,##0.00"
End Sub
Private Sub V6Overlay(ByVal title As String,ByVal subttl As String,ByVal x As Double,ByVal y As Double,ByVal w As Double,ByVal h As Double)
    Dim sh As Shape
    If dataOK Then V6Dashboard Else V6Sources
    Set sh=SShape("PopupShade",0,49,1120,641,COL_INK):sh.Fill.Transparency=0.72
    Panel "Popup",x,y,w,h
    TextAt "PopupTitle",Left$(title,50),x+18,y+12,w-36,30,20,COL_INK,True
    TextAt "PopupSub",Left$(subttl,60),x+18,y+43,w-36,19,11,COL_SUB
End Sub
Private Sub V6Numeric()
    Dim d As Boolean
    d=(types(filterCol)="Date")
    V6Overlay fields(filterCol),T("Choose a range","9078 64C7 7BC4 570D"),315,173,490,307
    TextAt "Lo",T("From","5F9E"),336,244,200,19,11,COL_SUB,True
    TextAt "Hi",T("To","81F3"),564,244,200,19,11,COL_SUB,True
    If d Then
        Btn "Start",Format$(chosenStart,"yyyy-mm-dd"),336,267,215,36,"StudioDateStart",False,True
        Btn "End",Format$(chosenEnd,"yyyy-mm-dd"),564,267,215,36,"StudioDateEnd",False,True
        TextAt "Bounds",Format$(dateMin,"yyyy-mm-dd") & " - " & Format$(dateMax,"yyyy-mm-dd"),336,317,443,22,11,COL_SUB
    Else
        Btn "Start",Format$(filterLo,"0.##"),336,267,215,36,"StudioNumberStart",False,True
        Btn "End",Format$(filterHi,"0.##"),564,267,215,36,"StudioNumberEnd",False,True
        TextAt "Bounds",V6N(minNum) & " - " & V6N(maxNum),336,317,443,22,11,COL_SUB
    End If
    Btn "NoFilter",T("Clear filter","6E05 9664 689D 4EF6"),336,410,137,35,"StudioClearOne"
    Btn "Cancel",T("Cancel","53D6 6D88"),482,410,137,35,"StudioReport"
    Btn "Apply",T("Apply","5957 7528"),629,410,150,35,"StudioApplyRange",True
End Sub
Private Sub V6Calendar()
    Dim lo As Date,hi As Date,a As Date,d As Date,j As Long,col As Long,row As Long,dayN As Long,ok As Boolean,labels As Variant,sel As Date
    CalendarLimits lo,hi:sel=IIf(dateTarget="Start",chosenStart,chosenEnd)
    V6Overlay IIf(dateTarget="Start",T("Start date","958B 59CB 65E5 671F"),T("End date","7D50 675F 65E5 671F")),fields(filterCol),320,110,480,446
    Btn "YearBack","<<",340,179,54,32,IIf(calendarAt>DateSerial(Year(lo),Month(lo),1),"StudioCalYearBack","")
    Btn "MonthBack","<",402,179,45,32,IIf(calendarAt>DateSerial(Year(lo),Month(lo),1),"StudioCalMonthBack","")
    TextAt "CalMonth",Format$(calendarAt,"yyyy-mm"),476,177,160,30,20,COL_INK,True
    Btn "MonthNext",">",660,179,45,32,IIf(DateAdd("m",1,calendarAt)<=hi,"StudioCalMonthNext","")
    Btn "YearNext",">>",713,179,55,32,IIf(DateAdd("m",1,calendarAt)<=hi,"StudioCalYearNext","")
    labels=Array("Mon","Tue","Wed","Thu","Fri","Sat","Sun")
    If lang Then labels=Array(Z("4E00"),Z("4E8C"),Z("4E09"),Z("56DB"),Z("4E94"),Z("516D"),Z("65E5"))
    For col=0 To 6:TextAt "Week" & col,CStr(labels(col)),346+col*63,222,40,21,10,COL_SUB,True:Next col
    a=calendarAt-(Weekday(calendarAt,vbMonday)-1)
    For j=0 To 41
        d=a+j:dayN=Day(d):col=j Mod 7:row=j \ 7
        If Month(d)=Month(calendarAt) Then
            ok=(d>=lo And d<=hi)
            Btn "Day" & dayN,CStr(dayN),340+col*63,247+row*38,54,33,IIf(ok,"StudioCalDay" & dayN,""),ok And d=sel
        End If
    Next j
    TextAt "Bounds",Format$(lo,"yyyy-mm-dd") & " - " & Format$(hi,"yyyy-mm-dd"),341,478,428,24,11,COL_SUB
    Btn "Cancel",T("Cancel","53D6 6D88"),648,514,121,28,"StudioCalCancel"
End Sub
Private Sub V6Pick()
    Dim i As Long,j As Long,y As Long
    V6Overlay T("Choose an option","9078 64C7 9805 76EE"),selectionType,257,91,606,505
    For j=1 To PAGE_SIZE
        i=(page-1)*PAGE_SIZE+j:If i>selectionN Then Exit For
        y=162+(j-1)*43
        Btn "pick" & j,Left$(selectionLabels(i),80),278,y,565,36,"StudioSlot" & j
    Next j
    If page>1 Then Btn "Previous","<",278,518,90,30,"StudioPrevious"
    TextAt "Page",CStr(page) & " / " & WorksheetFunction.Max(1,(selectionN+PAGE_SIZE-1) \ PAGE_SIZE),389,518,125,27,11,COL_SUB
    If page*PAGE_SIZE<selectionN Then Btn "NextPage",">",523,518,90,30,"StudioNextPage"
    If selectionType="filter value" Then Btn "ExactSearch",T("Search exact","641C 5C0B 78BA 5207 503C"),630,518,209,30,"V6ExactFilter"
    Btn "Done",T("Back","8FD4 56DE"),681,557,158,29,"StudioPickBack"
End Sub
Public Sub V6ExactFilter()
    Dim v As Variant
    v=Application.InputBox(T("Enter the exact value to match","8F38 5165 8981 5B8C 5168 7B26 5408 7684 503C"),T("Filter","7BE9 9078"),Type:=2)
    If VarType(v)=vbBoolean Then Exit Sub
    filterText(filterCol)=CStr(v):filterEnabled(filterCol)=True:Render "Report"
End Sub

Public Sub StudioSelfTest()
    Dim folder As String,i As Long,n As Long,expected As Variant,names As Variant,expectedC As Variant,baseN As Long
    If InStr(1,ThisWorkbook.Name,"WORKING",vbTextCompare)=0 Then Exit Sub
    On Error GoTo fatal
    Call EnsureStructure:BlankWorkspace
    lang=False:WS(CONFIG).Range("B1").Value2="EN":Render "Sources"
    Set testLog=EnsureSheet("QA V6"):testLog.Cells.Clear
    testLog.Columns("C").NumberFormat="@":testLog.Range("A1:C1").Value=Array("Test","Result","Evidence")
    testN=0:testFail=0:folder=ThisWorkbook.Path & Application.PathSeparator
    AssertTest "Blank launch and locked analytics",SetCount()=0 And Not dataOK And Len(WS("Studio").Shapes("NavReport").OnAction)=0
    ImportBook folder & "V6_Mixed_Fixtures.xlsx"
    AssertTest "20 independent datasets (empty and header-only ignored)",SetCount()=20,CStr(SetCount())
    names=Array("Retail","School","Inventory","SmallShop","ExpenseZH","StatusText","NumbersOnly","IDsOnly","DatesOnly","OneCategory","MixedNumeric","Percent","NumericID","Wide","DuplicateHeaders","BlankRows","InvalidDate","OneRecord","HighCardinality","LongText")
    expected=Array(240,5,4,3,3,3,3,3,3,3,12,3,3,4,2,3,12,1,210,3)
    expectedC=Array(6,3,3,2,3,2,1,1,1,2,2,2,2,12,4,2,2,2,2,2)
    For i=1 To SetCount()
        activeSet=i:ResetFilterState:LoadActive:V6Prepare
        AssertTest names(i-1) & " row and field counts",nr=expected(i-1) And nc=expectedC(i-1),nr & "/" & nc
        AssertTest names(i-1) & " matches all and no fabricated metric",matched=nr And (metricCol=0 Or valN6<=matched),V6MetricName() & " | " & matched & " | " & valN6
        Render "Report"
        AssertTest names(i-1) & " native dashboard",WS("Studio").Shapes("Title").TextFrame2.TextRange.Text<>"" And Len(WS("Studio").Shapes("Export").OnAction)>0
        Select Case i
        Case 1
            AssertTest "Retail default Revenue and actual Region",metricCol=6 And groupCol=3 And metricOp="Sum",V6MetricName() & " / " & groupCol
            filterEnabled(1)=True:filterMinimum(1)=CDbl(DateSerial(2025,3,1)):filterMaximum(1)=CDbl(DateSerial(2025,6,26))
            filterEnabled(4)=True:filterText(4)="Outdoor":V6Prepare
            AssertTest "Date plus category independently verified",matched=37 And Abs(sum6-12620.52)<0.005,matched & " / " & sum6
            AssertTest "Region chart and four months",gN6=4 And tN6=4 And gNames6(1)="Central" And Abs(gValues6(1)-4313.85)<0.005,gN6 & " / " & tN6
            V6WriteReport
            AssertTest "Export report actual total and group",Abs(WS("Report Data").Range("B2").Value2-12620.52)<0.005 And WS("Report Data").Range("D2").Value2="Central"
            detailCol6=3:detailKey6="Central":BuildDetail
            AssertTest "Actual drill-down export Central 11 rows",WorksheetFunction.CountA(WS("Filtered Data").Columns(1))=12 And Abs(WorksheetFunction.Sum(WS("Filtered Data").Columns(6))-4313.85)<0.005
            detailCol6=0:detailKey6="":WS("Studio").Activate
            filterCol=1:OpenFilterEditor:StudioDateStart
            AssertTest "Compact calendar interactive",Len(WS("Studio").Shapes("Day1").OnAction)>0 And WS("Studio").Shapes("Popup").Width<500
            Call StudioCalCancel:StudioApplyRange
            filterEnabled(6)=True:filterMinimum(6)=0:filterMaximum(6)=0:V6Prepare
            AssertTest "Zero-match case",matched=0 And tN6=0 And gN6=0
            Render "Report"
            AssertTest "No fabricated chart when no matches",WS("Studio").Shapes("NoMatch").TextFrame2.TextRange.Text<>""
        Case 2
            AssertTest "School average and distribution, no date",metricOp="Average" And Abs(sum6/valN6-80)<0.0001 And dateCol6=0 And hist6 And gN6=2
        Case 3
            AssertTest "Inventory ID not summed, quantity total",types(1)="Identifier" And metricCol=3 And sum6=20
        Case 4
            AssertTest "Small shop no invented date or location",dateCol6=0 And gField6=1 And sum6=44
        Case 5
            AssertTest "Chinese headers & negative amount",metricCol=3 And sum6=170 And min6=-30
        Case 6
            AssertTest "Text-only count and group",metricCol=0 And gN6>0 And Not hist6
        Case 7
            AssertTest "Numeric-only mean and distribution",metricCol=1 And metricOp="Average" And hist6 And Abs(sum6-5)<0.0001
        Case 8
            AssertTest "Identifier-only record preview no meaningless chart",metricCol=0 And gN6=0 And tN6=0
        Case 9
            AssertTest "Date-only counts by period",metricCol=0 And tN6=3
        Case 10
            AssertTest "Single category score average and distribution",metricOp="Average" And hist6 And valN6=3
        Case 11
            AssertTest "Mixed numeric skips invalid/missing",metricCol=2 And valN6=10 And matched=12 And sum6=55,valN6 & " / " & sum6
        Case 12
            AssertTest "Rates not automatically summed",metricOp="Average" And Abs(sum6/valN6-0.2)<0.00001
        Case 13
            AssertTest "Numeric identifiers excluded",types(1)="Identifier" And metricCol=2 And sum6=100
        Case 14
            AssertTest "Wide table supports all fields",nc=12
        Case 15
            AssertTest "Duplicate and missing header normalized",fields(2)<>fields(3) And Len(fields(4))>0,fields(2) & " / " & fields(3) & " / " & fields(4)
        Case 16
            AssertTest "Internal blank rows excluded",nr=3 And sum6=60
        Case 17
            AssertTest "Invalid date rejected",dateCol6=1 And V6DateKey(1,12,False)="",V6DateKey(1,12,False)
        Case 18
            AssertTest "One record produces meaningful KPI",matched=1 And sum6=42
        Case 19
            AssertTest "High cardinality not forced into chart",gN6=0 And hist6 And valN6=210
        Case 20
            AssertTest "Long comments are not graph categories",types(1)="Text" And metricCol=0
        End Select
    Next i
    activeSet=1:ResetFilterState:LoadActive:WS(CONFIG).Range("B2").Value2=1:Render "Report"
    Call StudioLanguage:AssertTest "Chinese language persists",lang And WS(CONFIG).Range("B1").Value2="ZH"
    Call StudioReport:AssertTest "Clicking analysis does not reset language",lang
    Call StudioLanguage:AssertTest "English language persists",Not lang
    testLog.Range("E1:F1").Value=Array("Tests",testN):testLog.Range("E2:F2").Value=Array("Failures",testFail)
    testLog.Visible=xlSheetVisible:ThisWorkbook.Save
    MsgBox "V6 QA: " & testN & " checks; " & testFail & " failures.",vbInformation
    Exit Sub
fatal:
    If Not testLog Is Nothing Then
        AssertTest "FATAL",False,CStr(Err.Number) & " " & Err.Description
        testLog.Range("E1:F1").Value=Array("Tests",testN):testLog.Range("E2:F2").Value=Array("Failures",testFail)
        testLog.Visible=xlSheetVisible:ThisWorkbook.Save
    End If
    MsgBox "V6 QA stopped: " & Err.Description,vbExclamation
End Sub
