Attribute VB_Name = "modDashboard"
'===============================================================================
' modDashboard - Home KPI cards, 12-month collection vs expense chart (columns +
' line), loan ageing chart (bars), 7-day collection vs disbursement (v1.8.0), this
' month's collection mix (v1.8.0), a reconciliation banner (v1.8.0) and today's due
' list. Chart data lives in the hidden columns AA:AL of the Home sheet (AH:AJ 7 days,
' AK:AL mix); the charts are told to plot hidden cells
' (PlotVisibleOnly = False), otherwise Excel draws them empty. AG1 / AG2 keep the
' first row and the length of the due list. Positions come from Dash_Layout (called
' by the core Home_Layout through App_HomeLayout) so the page follows the window
' width. Read-only: works in every licence state.
'===============================================================================
Option Explicit

Private Const KPI_MINW As Double = 136
Private Const KPI_H As Double = 76
Private Const CHART_H As Double = 270
Private Const GAP As Double = 14
Private Const HERO_H As Double = 96             ' v1.12.0: five big coloured cards at the top of Home
Private Const HERO_MINW As Double = 150

' The five numbers a manager looks at first, each in the colour of its work and opening that work
' when clicked: members (teal), savings (green), running loans (blue), today's collection (orange),
' overdue instalments (red).
Private Function HeroIds() As Variant
    HeroIds = Array("members", "savings", "loans", "today", "overdue")
End Function

Private Function HeroColor(ByVal id As String) As Long
    Select Case id
        Case "members": HeroColor = RGB(13, 148, 136)
        Case "savings": HeroColor = RGB(22, 163, 74)
        Case "loans": HeroColor = RGB(37, 99, 235)
        Case "today": HeroColor = RGB(234, 88, 12)
        Case Else: HeroColor = RGB(220, 38, 38)
    End Select
End Function

Private Function HeroIcon(ByVal id As String) As String
    Select Case id
        Case "members": HeroIcon = "1F465"            ' people
        Case "savings": HeroIcon = "1F4B0"            ' money bag
        Case "loans": HeroIcon = "1F3E6"              ' bank
        Case "today": HeroIcon = "1F4C5"              ' calendar
        Case Else: HeroIcon = "23F0"                  ' alarm clock
    End Select
End Function

Private Function HeroAction(ByVal id As String) As String
    Select Case id
        Case "members": HeroAction = "btnMemberFind"
        Case "savings": HeroAction = "btnSavings"
        Case "loans": HeroAction = "btnLoanList"
        Case "today": HeroAction = "btnCollect"
        Case Else: HeroAction = "btnOverdue"
    End Select
End Function

' Click on a big Home card: opens the work behind its number.
Public Sub Dash_HeroClick()
    Dim nm As String
    On Error Resume Next
    nm = CStr(Application.Caller)
    On Error GoTo 0
    If Left$(nm, 5) <> "hero_" Then Exit Sub
    Run_Action HeroAction(Mid$(nm, 6))
End Sub

' KPI cards: the released seven plus disbursed / bad loans / net profit / pending approvals;
' partners' capital for a partnership samity, share capital otherwise. v1.8.1: hand cash and
' bank (incl. mobile banking) on separate cards, DPS and FDR (count | balance) and the total
' disbursed since the start. The old combined "cashbank" card is kept (hidden) for old layouts.
Public Function Dash_KpiIds() As Variant
    If Partner_IsEnabled() Then
        Dash_KpiIds = Array("members", "partners", "savings", "dps", "fdr", "loans", "par", "badloans", "disbursed", _
                            "disbursedall", "collection", "netprofit", "cash", "bank", "pending")
    Else
        Dash_KpiIds = Array("members", "sharecap", "savings", "dps", "fdr", "loans", "par", "badloans", "disbursed", _
                            "disbursedall", "collection", "netprofit", "cash", "bank", "pending")
    End If
End Function

' Every card id that may be shown (the build draws all of them; layout hides the unused).
Private Function AllKpiIds() As Variant
    AllKpiIds = Array("members", "sharecap", "partners", "savings", "dps", "fdr", "loans", "par", "badloans", "disbursed", _
                      "disbursedall", "collection", "netprofit", "cashbank", "cash", "bank", "pending")
End Function

Private Function KpiColor(ByVal id As String) As Long
    Select Case id
        Case "members": KpiColor = RGB(13, 148, 136)        ' v1.12.0: colours of the work
        Case "sharecap": KpiColor = RGB(79, 70, 229)
        Case "savings": KpiColor = RGB(22, 163, 74)
        Case "loans": KpiColor = RGB(37, 99, 235)
        Case "par": KpiColor = RGB(220, 38, 38)
        Case "collection": KpiColor = RGB(234, 88, 12)
        Case "partners": KpiColor = RGB(124, 58, 237)
        Case "badloans": KpiColor = RGB(185, 28, 28)
        Case "disbursed": KpiColor = RGB(2, 132, 199)
        Case "netprofit": KpiColor = RGB(22, 163, 74)
        Case "pending": KpiColor = RGB(234, 88, 12)
        Case "dps": KpiColor = RGB(13, 148, 136)
        Case "fdr": KpiColor = RGB(101, 163, 13)
        Case "disbursedall": KpiColor = RGB(3, 105, 161)
        Case "cash": KpiColor = RGB(202, 138, 4)
        Case "bank": KpiColor = RGB(37, 99, 235)
        Case Else: KpiColor = RGB(71, 85, 105)
    End Select
End Function

' Build-time: KPI cards, charts and section captions (called from Home_Build).
Public Sub Dash_Build(ByVal s As Worksheet)
    Dim ids As Variant, i As Long, shp As Shape, co As ChartObject, nm As String
    ids = AllKpiIds()
    For i = s.Shapes.Count To 1 Step -1
        nm = LCase$(s.Shapes(i).Name)
        If Left$(nm, 3) = "kpi" Or Left$(nm, 5) = "dash_" Or Left$(nm, 5) = "hero_" Then s.Shapes(i).Delete
    Next i
    For i = s.ChartObjects.Count To 1 Step -1
        s.ChartObjects(i).Delete
    Next i
    ' v1.12.0: the five cards form one solid strip (no gaps), one colour per part; one soft shadow
    ' under the whole strip (hero_bg) instead of a border and shadow per card.
    Set shp = s.Shapes.AddShape(msoShapeRectangle, 0, 0, HERO_MINW, HERO_H)
    shp.Name = "hero_bg"
    shp.Line.Visible = msoFalse
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Placement = xlFreeFloating
    SoftShadow shp
    For i = 0 To UBound(HeroIds())
        Set shp = s.Shapes.AddShape(msoShapeRectangle, 0, 0, HERO_MINW, HERO_H)
        shp.Name = "hero_" & HeroIds()(i)
        shp.Fill.ForeColor.RGB = HeroColor(CStr(HeroIds()(i)))
        shp.Line.Visible = msoFalse
        shp.OnAction = "Dash_HeroClick"
        With shp.TextFrame2
            .MarginLeft = 16: .MarginRight = 10: .MarginTop = 6: .MarginBottom = 6
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoTrue
            .TextRange.ParagraphFormat.Alignment = msoAlignLeft
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
        shp.Placement = xlFreeFloating
    Next i
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 400, 100)
    shp.Name = "dash_panel"                               ' tinted background of the data cards
    shp.Line.Visible = msoFalse
    shp.Fill.ForeColor.RGB = RGB(225, 239, 235)
    shp.Adjustments.Item(1) = 0.04
    shp.Placement = xlFreeFloating
    For i = 0 To UBound(ids)
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, KPI_MINW, KPI_H)
        shp.Name = "kpi_" & ids(i)
        shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
        shp.Line.ForeColor.RGB = RGB(226, 232, 240)
        shp.Line.Weight = 0.75
        shp.Adjustments.Item(1) = 0.1
        SoftShadow shp
        With shp.TextFrame2
            .MarginLeft = 20: .MarginRight = 8: .MarginTop = 4: .MarginBottom = 4
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoTrue
            .TextRange.ParagraphFormat.Alignment = msoAlignLeft
            .TextRange.Font.Fill.ForeColor.RGB = RGB(15, 23, 42)
            .TextRange.Font.Size = 10.5
        End With
        shp.Placement = xlFreeFloating
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 4, KPI_H - 28)
        shp.Name = "kpix_" & ids(i)                      ' accent bar on the left of the card
        shp.Line.Visible = msoFalse
        shp.Fill.ForeColor.RGB = KpiColor(CStr(ids(i)))
        shp.Adjustments.Item(1) = 0.5
        shp.Placement = xlFreeFloating
    Next i
    Set shp = s.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 300, 24)
    shp.Name = "dash_due_cap"
    shp.Fill.Visible = msoFalse: shp.Line.Visible = msoFalse
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Font.Size = 13: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(15, 30, 51)
    End With
    Set shp = s.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 300, 26)
    shp.Name = "dash_recon"                               ' reconciliation banner (red when cash + bank do not reconcile)
    shp.Line.Visible = msoFalse
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 10: .MarginRight = 10: .MarginTop = 2: .MarginBottom = 2
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Font.Size = 10: .TextRange.Font.Bold = msoTrue
    End With
    s.Range("AA1:AL40").ClearContents
    s.Range("AA2:AA13").NumberFormat = "@"                ' month labels stay text (not dates)
    s.Range("AA1:AC1").Value2 = Array("Month", "Collection", "Expense")
    s.Range("AD1:AE1").Value2 = Array("Overdue", "Outstanding")
    ' 12-month collection (columns) and expense (line); colours and markers are cosmetic, so a
    ' property an older Excel does not know never stops the build
    On Error Resume Next
    Set co = s.ChartObjects.Add(0, 0, 480, CHART_H)
    co.Name = "chtCollect"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlColumnClustered
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AB1")
            .Values = s.Range("AB2:AB13")
            .XValues = s.Range("AA2:AA13")
            .ChartType = xlColumnClustered
            .Format.Fill.ForeColor.RGB = RGB(21, 101, 192)
        End With
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AC1")
            .Values = s.Range("AC2:AC13")
            .XValues = s.Range("AA2:AA13")
            .ChartType = xlLineMarkers
            .Format.Line.ForeColor.RGB = RGB(245, 158, 11)
            .Format.Line.Weight = 2.25
            .MarkerStyle = xlMarkerStyleCircle
            .MarkerSize = 5
            .MarkerBackgroundColor = RGB(245, 158, 11)
            .MarkerForegroundColor = RGB(245, 158, 11)
        End With
        .ChartGroups(1).GapWidth = 70
        .HasTitle = True
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    End With
    StyleChart co
    ' loan ageing (bars, current at the top)
    Set co = s.ChartObjects.Add(0, 0, 320, CHART_H)
    co.Name = "chtAgeing"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlBarClustered
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AE1")
            .Values = s.Range("AE2:AE6")
            .XValues = s.Range("AD2:AD6")
            .Format.Fill.ForeColor.RGB = RGB(21, 101, 192)
            .HasDataLabels = True
            .DataLabels.NumberFormat = "#,##0"
            .DataLabels.Position = xlLabelPositionOutsideEnd
        End With
        .ChartGroups(1).GapWidth = 60
        .Axes(xlCategory).ReversePlotOrder = True
        .HasTitle = True
        .HasLegend = False
    End With
    StyleChart co
    ' 7-day collection vs disbursement (v1.8.0)
    s.Range("AH2:AH8").NumberFormat = "@"
    s.Range("AH1:AJ1").Value2 = Array("Day", "Collection", "Disbursed")
    Set co = s.ChartObjects.Add(0, 0, 480, CHART_H)
    co.Name = "cht7Day"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlColumnClustered
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AI1")
            .Values = s.Range("AI2:AI8")
            .XValues = s.Range("AH2:AH8")
            .Format.Fill.ForeColor.RGB = RGB(22, 163, 74)
        End With
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AJ1")
            .Values = s.Range("AJ2:AJ8")
            .XValues = s.Range("AH2:AH8")
            .Format.Fill.ForeColor.RGB = RGB(2, 132, 199)
        End With
        .ChartGroups(1).GapWidth = 60
        .HasTitle = True
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    End With
    StyleChart co
    ' collection mix of this month (v1.8.0)
    s.Range("AK1:AL1").Value2 = Array("Type", "Amount")
    Set co = s.ChartObjects.Add(0, 0, 320, CHART_H)
    co.Name = "chtMix"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlBarClustered
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AL1")
            .Values = s.Range("AL2:AL9")
            .XValues = s.Range("AK2:AK9")
            .Format.Fill.ForeColor.RGB = RGB(124, 58, 237)
            .HasDataLabels = True
            .DataLabels.NumberFormat = "#,##0"
            .DataLabels.Position = xlLabelPositionOutsideEnd
        End With
        .ChartGroups(1).GapWidth = 60
        .Axes(xlCategory).ReversePlotOrder = True
        .HasTitle = True
        .HasLegend = False
    End With
    StyleChart co
    On Error GoTo 0
    s.Columns("AA:AL").Hidden = True
End Sub

Private Function CellRef(ByVal s As Worksheet, ByVal addr As String) As String
    CellRef = "'" & Replace(s.Name, "'", "''") & "'!" & s.Range(addr).Address
End Function

' Card look for a chart: white, light border, rounded, soft shadow, hidden data plotted.
Private Sub StyleChart(ByVal co As ChartObject)
    On Error Resume Next
    co.RoundedCorners = True
    co.Placement = xlFreeFloating
    SoftShadow co.ShapeRange
    With co.Chart
        .PlotVisibleOnly = False                         ' the data is in hidden columns
        .DisplayBlanksAs = xlZero
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .PlotArea.Format.Fill.Visible = msoFalse
        .Axes(xlValue).HasMajorGridlines = True
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .Axes(xlValue).Format.Line.Visible = msoFalse
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(203, 213, 225)
        .ChartArea.Font.Color = RGB(71, 85, 105)
        .ChartArea.Font.Size = 10
    End With
End Sub

' Positions the dashboard for the content width w (called by App_HomeLayout). region "top" =
' KPI cards above the menu, "bottom" = charts and the due list below it. Returns the next free y.
Public Function Dash_Layout(ByVal s As Worksheet, ByVal region As String, ByVal x0 As Double, _
                            ByVal y As Double, ByVal w As Double) As Double
    Dim ids As Variant, n As Long, perRow As Long, nRows As Long, i As Long, cw As Double, x As Double, yy As Double
    Dim c1 As Double, r0 As Long, nDue As Long, fr As Variant, k As Long, k2 As Variant
    On Error Resume Next
    If region = "top" Then                              ' v1.12.0: only the five big cards above the menu
        n = UBound(HeroIds()) + 1
        perRow = Int(w / HERO_MINW)
        If perRow < 1 Then perRow = 1
        If perRow > n Then perRow = n
        nRows = (n + perRow - 1) \ perRow
        perRow = (n + nRows - 1) \ nRows
        cw = w / perRow                                   ' joined: no gap between the parts
        For i = 0 To n - 1
            PlaceShape s, "hero_" & HeroIds()(i), x0 + (i Mod perRow) * cw, y + (i \ perRow) * HERO_H, cw, HERO_H
        Next i
        PlaceShape s, "hero_bg", x0, y, w, nRows * HERO_H
        Dash_Layout = y + nRows * HERO_H + 18
        Exit Function
    End If
    ' the detailed cards, then the reconciliation banner and the charts below the menu
    If region = "bottom" Then
        For Each k2 In AllKpiIds()                          ' cards not used for this society type are hidden
            s.Shapes("kpi_" & k2).Visible = msoFalse
            s.Shapes("kpix_" & k2).Visible = msoFalse
        Next k2
        ids = Dash_KpiIds()
        For Each k2 In ids
            s.Shapes("kpi_" & k2).Visible = msoTrue
            s.Shapes("kpix_" & k2).Visible = msoTrue
        Next k2
        n = UBound(ids) + 1
        perRow = Int((w + GAP) / (KPI_MINW + GAP))
        If perRow < 1 Then perRow = 1
        If perRow > n Then perRow = n
        nRows = (n + perRow - 1) \ perRow
        perRow = (n + nRows - 1) \ nRows                ' balanced rows (4 + 3, not 6 + 1)
        cw = (w - 2 * GAP - (perRow - 1) * GAP) / perRow    ' inside the tinted panel
        For i = 0 To n - 1
            x = x0 + GAP + (i Mod perRow) * (cw + GAP)
            yy = y + GAP + (i \ perRow) * (KPI_H + GAP)
            PlaceShape s, "kpi_" & ids(i), x, yy, cw, KPI_H
            PlaceShape s, "kpix_" & ids(i), x + 9, yy + 14, 4, KPI_H - 28
        Next i
        PlaceShape s, "dash_panel", x0, y, w, nRows * (KPI_H + GAP) + GAP
        y = y + nRows * (KPI_H + GAP) + GAP + 14
    End If
    ' reconciliation banner, then charts: two per row on wide screens, one above the other on narrow ones
    PlaceShape s, "dash_recon", x0, y, w, 26
    y = y + 26 + GAP
    If w >= 880 Then
        c1 = Int((w - GAP) * 0.6)
        PlaceShape s, "chtCollect", x0, y, c1, CHART_H
        PlaceShape s, "chtAgeing", x0 + c1 + GAP, y, w - GAP - c1, CHART_H
        y = y + CHART_H + GAP
        PlaceShape s, "cht7Day", x0, y, c1, CHART_H
        PlaceShape s, "chtMix", x0 + c1 + GAP, y, w - GAP - c1, CHART_H
        y = y + CHART_H + 20
    Else
        PlaceShape s, "chtCollect", x0, y, w, CHART_H
        PlaceShape s, "chtAgeing", x0, y + CHART_H + GAP, w, CHART_H
        PlaceShape s, "cht7Day", x0, y + 2 * (CHART_H + GAP), w, CHART_H
        PlaceShape s, "chtMix", x0, y + 3 * (CHART_H + GAP), w, CHART_H
        y = y + 4 * CHART_H + 3 * GAP + 20
    End If
    PlaceShape s, "dash_due_cap", x0, y, w, 24
    y = y + 30
    r0 = 6
    Do While s.Rows(r0).Top < y And r0 < 500
        r0 = r0 + 1
    Loop
    s.Range("AG1").Value2 = r0
    ' due list columns B:F share the content width: loan no, member no, name, mobile, amount
    fr = Array(0.15, 0.13, 0.36, 0.18, 0.18)
    For k = 0 To 4
        SetColPoints s, 2 + k, w * fr(k)
    Next k
    nDue = CLng(Val(s.Range("AG2").Value2))
    If nDue < 1 Then nDue = 1
    Dash_Layout = s.Rows(r0 + nDue + 1).Top + 6
End Function

Private Sub PlaceShape(ByVal s As Worksheet, ByVal nm As String, ByVal x As Double, ByVal y As Double, _
                       ByVal wd As Double, ByVal ht As Double)
    Dim shp As Shape
    On Error Resume Next
    Set shp = s.Shapes(nm)
    If shp Is Nothing Then Exit Sub
    shp.Left = x: shp.Top = y: shp.Width = wd: shp.Height = ht
End Sub

' "Nov 26" (Bangla month names, Bangla digits when set): month axis labels in the screen language.
Private Function MonthLabel(ByVal m As Date) As String
    Dim names As Variant
    names = Split(T("dash.months"), ",")
    MonthLabel = Trim$(names(Month(m) - 1)) & " " & Format$(m, "yy")
    If UseBnDigits() Then MonthLabel = ToBnDigits(MonthLabel)
End Function

Public Sub Dash_Refresh()
    Dim s As Worksheet, d As Object, k As Variant, shp As Shape, fn As String, i As Long, m As Date, mk As String
    Dim coll As Object, expn As Object, a As Variant, b() As Double, par As Double, cashbank As Currency, acc As Variant
    Dim monthColl As Double, target As Double, rows() As Variant, n As Long, c As Collection
    Dim r0 As Long, hdr As Range, body As Range, agg As Object, dc As Object, dd As Object, mix As Object, dy As Date
    Dim cnt As Long, grp() As Double, bad As Double, mk2 As Variant, mrow As Long
    Dim handCash As Double, sv As Object, allAmt As Double, allCnt As Long
    On Error GoTo EH
    Set s = WS("shHome")
    If s Is Nothing Then Exit Sub
    gDataBusy = gDataBusy + 1                       ' no sheet protection while the charts redraw (modData)
    Sheet_Unprotect s                               ' charts and cards change: Home may be protected without
    '                                                 UserInterfaceOnly (that flag is lost when the file is reopened)
    fn = UI_Font()
    Application.ScreenUpdating = False
    ' --- 12-month series (hidden columns AA:AC)
    Set coll = NewDict(): Set expn = NewDict()
    a = Data_GetAll("tblReceipts")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then
                mk = MonthKey(CDate(NzNum(a(i, Data_Col("tblReceipts", "ReceiptDate")))))
                coll(mk) = NzNum(coll(mk)) + NzNum(a(i, Data_Col("tblReceipts", "TotalAmount")))
            End If
        Next i
    End If
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If Acc_Type(NzStr(a(i, Data_Col("tblVoucherLines", "AccountCode")))) = "Expense" Then
                mk = MonthKey(CDate(NzNum(a(i, Data_Col("tblVoucherLines", "VoucherDate")))))
                expn(mk) = NzNum(expn(mk)) + NzNum(a(i, Data_Col("tblVoucherLines", "Debit"))) - NzNum(a(i, Data_Col("tblVoucherLines", "Credit")))
            End If
        Next i
    End If
    ReDim rows(1 To 12, 1 To 3)
    For i = 1 To 12
        m = DateSerial(Year(Date), Month(Date) - 12 + i, 1)
        mk = MonthKey(m)
        rows(i, 1) = MonthLabel(m): rows(i, 2) = RoundHalfUp(NzNum(coll(mk)), 0): rows(i, 3) = RoundHalfUp(NzNum(expn(mk)), 0)
    Next i
    s.Range("AA2:AA13").NumberFormat = "@"
    s.Range("AA2:AC13").Value2 = rows
    s.Range("AA1:AC1").Value2 = Array(T("dash.month"), T("dash.collection"), T("dash.expense"))    ' legend
    par = Loan_Portfolio(Date, b)
    s.Range("AD1:AE1").Value2 = Array(T("dash.bucket"), T("dash.outstanding"))
    For i = 0 To 4
        s.Cells(2 + i, 30).Value2 = Loan_BucketLabel(i)                                          ' bar labels (limits from Settings)
        s.Cells(2 + i, 31).Value2 = RoundHalfUp(b(i), 0)
    Next i
    ' --- 7 days (AH:AJ) and this month's collection mix (AK:AL)
    Set dc = Dash_DailyCollection(Date - 6, Date): Set dd = Dash_DailyDisbursed(Date - 6, Date)
    s.Range("AH2:AH8").NumberFormat = "@"
    For i = 0 To 6
        dy = Date - 6 + i
        s.Cells(2 + i, 34).Value2 = IIf(UseBnDigits(), ToBnDigits(Format$(dy, "dd-mm")), Format$(dy, "dd-mm"))
        s.Cells(2 + i, 35).Value2 = RoundHalfUp(NzNum(dc(CStr(CLng(dy)))), 0)
        s.Cells(2 + i, 36).Value2 = RoundHalfUp(NzNum(dd(CStr(CLng(dy)))), 0)
    Next i
    s.Range("AH1:AJ1").Value2 = Array(T("rpt.date"), T("dash.collection"), T("rpt.disbursed"))
    Set mix = Dash_LineMix(DateSerial(Year(Date), Month(Date), 1), Date)
    s.Range("AK2:AL9").ClearContents
    mrow = 2
    For Each mk2 In Array("LoanPrincipal", "LoanSC", "LoanSavings", "Savings", "Share", "LoanFee", "Bill", "Other")
        s.Cells(mrow, 37).Value2 = T("rcpt.lt." & mk2)
        s.Cells(mrow, 38).Value2 = RoundHalfUp(NzNum(mix(mk2)), 0)
        mrow = mrow + 1
    Next mk2
    s.Range("AK1:AL1").Value2 = Array(T("rpt.particulars"), T("rpt.amount"))
    ' --- chart texts in the screen language
    On Error Resume Next
    With s.ChartObjects("cht7Day").Chart
        .PlotVisibleOnly = False
        .ChartTitle.Text = T("dash.chart3")
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(15, 23, 42)
        .Legend.Font.Name = fn
    End With
    With s.ChartObjects("chtMix").Chart
        .PlotVisibleOnly = False
        .ChartTitle.Text = T("dash.chart4")
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(15, 23, 42)
        .Axes(xlCategory).TickLabels.Font.Name = fn
    End With
    With s.ChartObjects("chtCollect").Chart
        .PlotVisibleOnly = False
        .ChartTitle.Text = T("dash.chart1")
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(15, 23, 42)
        .Legend.Font.Name = fn
        .Axes(xlCategory).TickLabels.Font.Name = fn
    End With
    With s.ChartObjects("chtAgeing").Chart
        .PlotVisibleOnly = False
        .ChartTitle.Text = T("dash.chart2")
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .ChartTitle.Font.Size = 11: .ChartTitle.Font.Bold = True: .ChartTitle.Font.Color = RGB(15, 23, 42)
        .Axes(xlCategory).TickLabels.Font.Name = fn
        For i = 1 To 5                                   ' green (current) to red (over 180 days)
            .SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = Choose(i, RGB(16, 185, 129), RGB(132, 204, 22), _
                RGB(245, 158, 11), RGB(249, 115, 22), RGB(220, 38, 38))
        Next i
    End With
    Dim co As ChartObject
    For Each co In s.ChartObjects                      ' v1.12.0: charts take the new cell values now
        co.Chart.Refresh                               ' (with screen updating off they could stay stale)
    Next co
    On Error GoTo EH
    ' --- KPI cards: label (small, slate) and value (large, bold)
    monthColl = NzNum(coll(MonthKey(Date)))
    target = Val(Setting_Get("MonthlyCollectionTarget", "0"))
    Set agg = Dash_Agg(Date)                            ' one pass over the ledger
    cashbank = CCur(agg("cbBal"))
    bad = Dash_BadLoans(Date, cnt, grp)
    Set d = NewDict()
    d("members") = FmtNum(Mem_Count("Active"))
    d("sharecap") = FmtMoney(Shr_TotalCapital(), False, 0)
    If Partner_IsEnabled() Then d("partners") = FmtMoney(Partner_TotalCapital(Date), False, 0)
    d("badloans") = FmtNum(cnt) & "  |  " & FmtMoney(bad, False, 0)
    d("disbursed") = FmtMoney(Dash_Disbursed(Date, DP_MONTH), False, 0)
    d("netprofit") = FmtMoney(Dash_NetProfit(agg, DP_MONTH), False, 0)
    d("pending") = FmtNum(Wf_PendingCount())
    d("savings") = FmtMoney(Sav_GrandTotal(), False, 0)
    d("loans") = FmtMoney(Loan_TotalOutstanding(), False, 0)
    d("par") = Format$(par, "0.0") & "%"
    d("collection") = FmtMoney(monthColl, False, 0) & IIf(target > 0, " / " & FmtMoney(target, False, 0), "")
    d("cashbank") = FmtMoney(cashbank, False, 0)
    handCash = Dash_Bal(agg, Acc_For("CASH"))           ' the CASH role account; bank = every other cash/bank account
    d("cash") = FmtMoney(handCash, False, 0)
    d("bank") = FmtMoney(cashbank - handCash, False, 0)
    Set sv = Dash_Savings(Date)
    d("dps") = FmtNum(sv("DPS")(0)) & "  |  " & FmtMoney(sv("DPS")(1), False, 0)
    d("fdr") = FmtNum(sv("FDR")(0)) & "  |  " & FmtMoney(sv("FDR")(1), False, 0)
    allAmt = Dash_Disbursed(Date, DP_ALL, allCnt)
    d("disbursedall") = FmtNum(allCnt) & "  |  " & FmtMoney(allAmt, False, 0)
    For Each k In d.Keys
        Set shp = Nothing
        On Error Resume Next
        Set shp = s.Shapes("kpi_" & k)
        On Error GoTo EH
        If Not shp Is Nothing Then
            If k = "par" Then
                shp.TextFrame2.TextRange.Text = TF("dash.kpi.parn", Loan_AgeLimit(1)) & vbCr & d(k)
            Else
                shp.TextFrame2.TextRange.Text = T("dash.kpi." & k) & vbCr & d(k)    ' vbCr = new paragraph
            End If
            With shp.TextFrame2.TextRange
                .Font.Name = fn
                .Font.NameComplexScript = fn
                .ParagraphFormat.Alignment = msoAlignLeft
                .Paragraphs(1).Font.Size = 11.5
                .Paragraphs(1).Font.Bold = msoFalse
                .Paragraphs(1).Font.Fill.ForeColor.RGB = RGB(100, 116, 139)
                .Paragraphs(2).Font.Size = 17
                .Paragraphs(2).Font.Bold = msoTrue
                .Paragraphs(2).Font.Fill.ForeColor.RGB = RGB(15, 23, 42)
                If k = "par" Then .Paragraphs(2).Font.Fill.ForeColor.RGB = IIf(par > 5, RGB(220, 38, 38), RGB(22, 163, 74))
            End With
            If k = "par" Then
                On Error Resume Next
                s.Shapes("kpix_par").Fill.ForeColor.RGB = IIf(par > 5, RGB(220, 38, 38), RGB(22, 163, 74))
                On Error GoTo EH
            End If
        End If
    Next k
    ' --- reconciliation banner
    On Error Resume Next
    With s.Shapes("dash_recon")
        If Dash_ReconOK(agg) Then
            .TextFrame2.TextRange.Text = UniChar("2714") & "  " & TF("dash.recon.ok", FmtMoney(agg("cbBal")))
            .Fill.ForeColor.RGB = RGB(220, 252, 231): .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(22, 101, 52)
        Else
            .TextFrame2.TextRange.Text = UniChar("26A0") & "  " & T("dash.recon.bad") & "  " & FmtMoney(agg("cbBal")) & " / " & _
                FmtMoney(agg("cbIn") - agg("cbOut"))
            .Fill.ForeColor.RGB = RGB(254, 226, 226): .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(153, 27, 27)
        End If
        .TextFrame2.TextRange.Font.Name = fn
        .TextFrame2.TextRange.Font.NameComplexScript = fn
    End With
    On Error GoTo EH
    ' --- today's due list: a styled table under the charts (first row in AG1, set by Dash_Layout)
    On Error Resume Next
    s.Shapes("dash_due_cap").TextFrame2.TextRange.Text = T("dash.duetoday")
    s.Shapes("dash_due_cap").TextFrame2.TextRange.Font.Name = fn
    s.Shapes("dash_due_cap").TextFrame2.TextRange.Font.NameComplexScript = fn
    On Error GoTo EH
    r0 = CLng(Val(s.Range("AG1").Value2))
    If r0 < 6 Then r0 = 47
    With s.Range("B6:H400")
        .Clear
        .Interior.Color = RGB(243, 246, 250)
    End With
    Set c = TodayDue()
    HeroRefresh s, fn, NzNum(dc(CStr(CLng(Date)))), c
    Set hdr = s.Range(s.Cells(r0, 2), s.Cells(r0, 6))
    hdr.Value2 = Array(T("rpt.loanno"), T("rpt.memberno"), T("rpt.name"), T("rpt.mobile"), T("rpt.amount"))
    With hdr
        .Font.Bold = True: .Font.Color = RGB(71, 85, 105): .Font.Size = 11
        .Interior.Color = RGB(226, 232, 240)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    s.Cells(r0, 6).HorizontalAlignment = xlRight
    n = 0
    For i = 1 To c.Count
        If i > 28 Then Exit For
        s.Range(s.Cells(r0 + i, 2), s.Cells(r0 + i, 6)).Value2 = c(i)
        n = n + 1
    Next i
    If n = 0 Then
        s.Cells(r0 + 1, 2).Value2 = T("rpt.nodata")
        s.Cells(r0 + 1, 2).Font.Italic = True
        s.Cells(r0 + 1, 2).Font.Color = RGB(100, 116, 139)
    End If
    Set body = s.Range(s.Cells(r0 + 1, 2), s.Cells(r0 + IIf(n = 0, 1, n), 6))
    With body
        .Interior.Color = RGB(255, 255, 255)
        .Font.Size = 11
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    On Error Resume Next
    body.Borders(xlEdgeBottom).Color = RGB(226, 232, 240)
    If n > 1 Then body.Borders(xlInsideHorizontal).Color = RGB(226, 232, 240)
    On Error GoTo EH
    For i = 2 To n Step 2                                ' zebra rows
        s.Range(s.Cells(r0 + i, 2), s.Cells(r0 + i, 6)).Interior.Color = RGB(248, 250, 252)
    Next i
    s.Range(s.Cells(r0, 2), s.Cells(r0 + IIf(n = 0, 1, n), 6)).RowHeight = 21
    s.Range(s.Cells(r0 + 1, 6), s.Cells(r0 + 30, 6)).NumberFormat = MoneyNumberFormat()
    s.Range(s.Cells(r0 + 1, 6), s.Cells(r0 + 30, 6)).HorizontalAlignment = xlRight
    s.Range(s.Cells(r0, 2), s.Cells(r0 + 30, 8)).Font.Name = fn
    s.Range("AG2").Value2 = IIf(n = 0, 1, n)
    Home_PlaceFooter s.Rows(r0 + IIf(n = 0, 1, n) + 1).Top
    Application.ScreenUpdating = True
    If gDataBusy > 0 Then gDataBusy = gDataBusy - 1
    Sheet_ProtectLater s
    Exit Sub
EH:
    If gDataBusy > 0 Then gDataBusy = gDataBusy - 1
    Application.ScreenUpdating = True
    Sheet_ProtectLater s
    gUIErrors = gUIErrors & "Dash_Refresh " & Err.Number & " " & Err.Description & vbLf   ' seen by dev checks
    Debug.Print "Dash_Refresh: " & Err.Description
End Sub

' Texts of the five big cards: icon and label on the first line, the number on the second.
Private Sub HeroRefresh(ByVal s As Worksheet, ByVal fn As String, ByVal todayAmt As Double, ByVal due As Collection)
    Dim id As Variant, shp As Shape, v As String, i As Long, dueAmt As Double
    On Error Resume Next
    For i = 1 To due.Count
        dueAmt = dueAmt + NzNum(due(i)(4))
    Next i
    For Each id In HeroIds()
        Select Case id
            Case "members": v = FmtNum(Mem_Count("Active"))
            Case "savings": v = FmtMoney(Sav_GrandTotal(), False, 0)
            Case "loans": v = FmtMoney(Loan_TotalOutstanding(), False, 0)
            Case "today": v = FmtMoney(todayAmt, False, 0)
            Case Else: v = TF("dash.hero.overdueval", FmtNum(due.Count), FmtMoney(dueAmt, False, 0))
        End Select
        Set shp = Nothing
        Set shp = s.Shapes("hero_" & id)
        If Not shp Is Nothing Then
            shp.TextFrame2.TextRange.Text = UniChar(HeroIcon(CStr(id))) & "  " & T("dash.hero." & id) & vbCr & v
            With shp.TextFrame2.TextRange
                .Font.Name = fn
                .Font.NameComplexScript = fn
                .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .Paragraphs(1).Font.Size = 14
                .Paragraphs(1).Font.Bold = msoFalse
                .Paragraphs(1).Characters(1, 2).Font.Name = "Segoe UI Emoji"
                .Paragraphs(2).Font.Size = 17                ' one size for all five (the overdue line must fit)
                .Paragraphs(2).Font.Bold = msoTrue
            End With
        End If
    Next id
End Sub

Private Function TodayDue() As Collection
    Dim c As New Collection, a As Variant, i As Long, due As Double, m As Object, nm As String
    a = Data_Select("tblLoans", "Status", "Active")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            due = Loan_DueNow(NzStr(a(i, 1)), Date)
            If due > 0 Then
                Set m = Mem_Get(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
                If Sec_Role() <> ROLE_COLLECTOR Or NzStr(m("AreaID")) = Sec_AreaID() Or LenB(Sec_AreaID()) = 0 Then
                    nm = NzStr(m("NameBn"))                 ' member name in the screen language when it is filled in
                    If Lang_Current() = "en" And LenB(NzStr(m("NameEn"))) > 0 Then nm = NzStr(m("NameEn"))
                    c.Add Array(NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), NzStr(m("MemberNo")), nm, NzStr(m("Mobile")), due)
                End If
            End If
        Next i
    End If
    Set TodayDue = c
End Function
