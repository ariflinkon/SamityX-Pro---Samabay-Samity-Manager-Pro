Attribute VB_Name = "modDashboard"
'===============================================================================
' modDashboard (v2.0.0) - the Home dashboard under the quick links (kit 1.5 sidebar Home):
'   KPI cards     12 white cards in rows of four: a coloured icon badge, the name and the figure;
'                 a click opens the work behind the figure (Dash_KpiClick).
'   charts        "collection and expense, last 12 months" (green / blue columns) and "loan ageing"
'                 (bars, green = current to red = old), each under a dark blue title band.
'   due list      "instalments due today" as a table (no., loan no., member no., name, mobile, amount)
'                 under a title band with the total on the right.
'   big buttons   add member, new collection, new loan, reports, backup, settings (region "bottom").
' A red warning line above the charts appears only when cash + bank do not reconcile.
' Chart data lives in the hidden columns AA:AE of the Home sheet (PlotVisibleOnly = False, or Excel
' draws the charts empty). AG1 / AG2 keep the first row and the length of the due list. Positions come
' from Dash_Layout (called by the kit's Home layout through App_HomeLayout), so the page follows the
' window width. Read-only: works in every licence state.
' v2.0.0 removed: the five coloured hero cards, the 7-day and collection-mix charts (both are in the
' full dashboard report, Collection > Full dashboard) and the always-on reconciliation banner.
'===============================================================================
Option Explicit

Private Const KPI_MINW As Double = 190
Private Const KPI_H As Double = 72
Private Const CHART_H As Double = 236
Private Const BAND_H As Double = 32
Private Const GAP As Double = 12
Private Const ACT_H As Double = 58

' The twelve cards, in reading order (partners' capital replaces share capital for a partnership samity).
Public Function Dash_KpiIds() As Variant
    Dash_KpiIds = Array("members", IIf(Partner_IsEnabled(), "partners", "sharecap"), "savings", "dps", _
                        "loans", "collection", "disbursed", "par", "cash", "bank", "fdr", "pending")
End Function

' Every card id that may be shown (the build draws all of them; layout hides the unused).
Private Function AllKpiIds() As Variant
    AllKpiIds = Array("members", "sharecap", "partners", "savings", "dps", "fdr", "loans", "par", "disbursed", _
                      "collection", "cash", "bank", "pending")
End Function

Private Function KpiColor(ByVal id As String) As Long
    Select Case id
        Case "members": KpiColor = RGB(13, 148, 136)
        Case "sharecap": KpiColor = RGB(79, 70, 229)
        Case "partners": KpiColor = RGB(124, 58, 237)
        Case "savings": KpiColor = RGB(22, 163, 74)
        Case "dps": KpiColor = RGB(8, 145, 178)
        Case "fdr": KpiColor = RGB(101, 163, 13)
        Case "loans": KpiColor = RGB(37, 99, 235)
        Case "par": KpiColor = RGB(220, 38, 38)
        Case "disbursed": KpiColor = RGB(2, 132, 199)
        Case "collection": KpiColor = RGB(234, 88, 12)
        Case "cash": KpiColor = RGB(202, 138, 4)
        Case "bank": KpiColor = RGB(30, 64, 175)
        Case "pending": KpiColor = RGB(217, 119, 6)
        Case Else: KpiColor = RGB(71, 85, 105)
    End Select
End Function

Private Function KpiIcon(ByVal id As String) As String
    Select Case id
        Case "members": KpiIcon = "1F465"            ' people
        Case "sharecap": KpiIcon = "1F4C8"           ' rising chart
        Case "partners": KpiIcon = "1F4BC"           ' briefcase
        Case "savings": KpiIcon = "1F4B0"            ' money bag
        Case "dps": KpiIcon = "1F4C6"                ' calendar
        Case "fdr": KpiIcon = "1F512"                ' lock
        Case "loans": KpiIcon = "1F3E6"              ' bank
        Case "par": KpiIcon = "26A0"                 ' warning
        Case "disbursed": KpiIcon = "1F4E4"          ' outgoing
        Case "collection": KpiIcon = "1F4B5"         ' banknote
        Case "cash": KpiIcon = "1F45B"               ' purse
        Case "bank": KpiIcon = "1F3E7"               ' cash machine
        Case Else: KpiIcon = "231B"                  ' hourglass
    End Select
End Function

' The work behind a card.
Private Function KpiAction(ByVal id As String) As String
    Select Case id
        Case "members": KpiAction = "btnMemberFind"
        Case "sharecap": KpiAction = "btnShare"
        Case "partners": KpiAction = "btnPartners"
        Case "savings", "dps", "fdr": KpiAction = "btnSavings"
        Case "loans": KpiAction = "btnLoanList"
        Case "par": KpiAction = "btnOverdue"
        Case "disbursed": KpiAction = "btnLoanDisburse"
        Case "collection": KpiAction = "btnCollect"
        Case "cash", "bank": KpiAction = "btnCashBook"
        Case Else: KpiAction = "btnApprovals"
    End Select
End Function

Public Sub Dash_KpiClick()
    Dim nm As String
    On Error Resume Next
    nm = CStr(Application.Caller)
    On Error GoTo 0
    If Left$(nm, 4) = "kpi_" Then Run_Action KpiAction(Mid$(nm, 5))
    If Left$(nm, 5) = "kpii_" Then Run_Action KpiAction(Mid$(nm, 6))
End Sub

' Big buttons at the bottom of Home: the most used work in one click (shapes act_<button id>).
Public Function Dash_ActionIds() As Variant
    Dash_ActionIds = Array("btnMemberNew", "btnCollect", "btnLoanApply", "btnReports", "btnBackup", "btnSettings")
End Function

Private Function ActIcon(ByVal id As String) As String
    Select Case id
        Case "btnMemberNew": ActIcon = "1F464"
        Case "btnCollect": ActIcon = "1F4B5"
        Case "btnLoanApply": ActIcon = "1F4DD"
        Case "btnReports": ActIcon = "1F4CA"
        Case "btnBackup": ActIcon = "1F4BE"
        Case Else: ActIcon = "2699"
    End Select
End Function

' Build-time: cards, charts, title bands and buttons (called from the kit's Home build).
Public Sub Dash_Build(ByVal s As Worksheet)
    Dim ids As Variant, i As Long, shp As Shape, co As ChartObject, nm As String, v As Variant
    For i = s.Shapes.Count To 1 Step -1
        nm = LCase$(s.Shapes(i).Name)
        If Left$(nm, 3) = "kpi" Or Left$(nm, 5) = "dash_" Or Left$(nm, 5) = "hero_" Or Left$(nm, 4) = "act_" Then s.Shapes(i).Delete
    Next i
    For i = s.ChartObjects.Count To 1 Step -1
        s.ChartObjects(i).Delete
    Next i
    ids = AllKpiIds()
    For i = 0 To UBound(ids)
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, KPI_MINW, KPI_H)
        shp.Name = "kpi_" & ids(i)
        shp.OnAction = "Dash_KpiClick"
        shp.Fill.ForeColor.RGB = CLR_SURFACE
        shp.Line.ForeColor.RGB = CLR_LINE
        shp.Line.Weight = 0.75
        shp.Adjustments.Item(1) = 0.12
        SoftShadow shp
        With shp.TextFrame2
            .MarginLeft = 70: .MarginRight = 8: .MarginTop = 4: .MarginBottom = 4
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoTrue
            .TextRange.ParagraphFormat.Alignment = msoAlignLeft
            .TextRange.Font.Fill.ForeColor.RGB = CLR_TEXT
        End With
        shp.Placement = xlFreeFloating
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 46, 46)
        shp.Name = "kpii_" & ids(i)                     ' icon badge on the left of the card
        shp.OnAction = "Dash_KpiClick"
        shp.Line.Visible = msoFalse
        shp.Adjustments.Item(1) = 0.25
        shp.Fill.ForeColor.RGB = KpiColor(CStr(ids(i)))
        shp.Fill.Transparency = 0.86
        With shp.TextFrame2
            .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoFalse
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Text = UniChar(KpiIcon(CStr(ids(i))))
            .TextRange.Font.Name = "Segoe UI Symbol"
            .TextRange.Font.Size = 22
            .TextRange.Font.Fill.ForeColor.RGB = KpiColor(CStr(ids(i)))
        End With
        shp.Placement = xlFreeFloating
    Next i
    ' warning line (only when cash + bank do not reconcile)
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 300, 28)
    shp.Name = "dash_recon"
    shp.Line.Visible = msoFalse
    shp.Adjustments.Item(1) = 0.3
    shp.Fill.ForeColor.RGB = RGB(254, 226, 226)
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 12: .MarginRight = 10: .MarginTop = 2: .MarginBottom = 2
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Font.Size = 11: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = RGB(153, 27, 27)
    End With
    shp.Visible = msoFalse
    ' title bands of the two charts and of the due list
    For Each v In Array("dash_ch1_hdr", "dash_ch2_hdr", "dash_due_hdr")
        Set shp = s.Shapes.AddShape(msoShapeRound2SameRectangle, 0, 0, 300, BAND_H)
        shp.Name = CStr(v)
        shp.Line.Visible = msoFalse
        shp.Fill.ForeColor.RGB = CLR_NAVY
        shp.Adjustments.Item(1) = 0.25
        shp.Placement = xlFreeFloating
        With shp.TextFrame2
            .MarginLeft = 12: .MarginRight = 12: .MarginTop = 0: .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoFalse
            .TextRange.ParagraphFormat.Alignment = msoAlignLeft
            .TextRange.Font.Size = 12.5: .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    Next v
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 160, 22)
    shp.Name = "dash_due_total"                          ' "total: 3 members | 5,842" on the due list band
    shp.Line.Visible = msoFalse
    shp.Adjustments.Item(1) = 0.5
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 10: .MarginRight = 10: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Font.Size = 11: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = CLR_NAVY
    End With
    ' big action buttons
    For Each v In Dash_ActionIds()
        nm = CStr(v)
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 150, ACT_H)
        shp.Name = "act_" & nm
        shp.OnAction = "Home_TileClick"
        shp.Line.Visible = msoFalse
        shp.Adjustments.Item(1) = 0.18
        shp.Fill.TwoColorGradient msoGradientHorizontal, 1
        shp.Fill.ForeColor.RGB = IIf(nm = "btnSettings", RGB(21, 128, 61), CLR_PRIMARY)
        shp.Fill.BackColor.RGB = IIf(nm = "btnSettings", RGB(22, 163, 74), CLR_NAVY2)
        SoftShadow shp
        With shp.TextFrame2
            .MarginLeft = 4: .MarginRight = 4: .MarginTop = 2: .MarginBottom = 2
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoTrue
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
        shp.Placement = xlFreeFloating
    Next v
    s.Range("AA1:AL40").ClearContents
    s.Range("AA2:AA13").NumberFormat = "@"                ' month labels stay text (not dates)
    s.Range("AA1:AC1").Value2 = Array("Month", "Collection", "Expense")
    s.Range("AD1:AE1").Value2 = Array("Overdue", "Outstanding")
    ' 12-month collection and expense (columns); colours are cosmetic, so a property an older Excel
    ' does not know never stops the build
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
            .Format.Fill.ForeColor.RGB = RGB(22, 163, 74)
        End With
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AC1")
            .Values = s.Range("AC2:AC13")
            .XValues = s.Range("AA2:AA13")
            .Format.Fill.ForeColor.RGB = RGB(37, 99, 235)
        End With
        .ChartGroups(1).GapWidth = 80
        .ChartGroups(1).Overlap = -10
        .HasTitle = False
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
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
            .Format.Fill.ForeColor.RGB = RGB(22, 163, 74)
            .HasDataLabels = True
            .DataLabels.NumberFormat = "#,##0"
            .DataLabels.Position = xlLabelPositionOutsideEnd
        End With
        .ChartGroups(1).GapWidth = 50
        .Axes(xlCategory).ReversePlotOrder = True
        .HasTitle = False
        .HasLegend = False
    End With
    StyleChart co
    On Error GoTo 0
    s.Columns("AA:AL").Hidden = True
End Sub

Private Function CellRef(ByVal s As Worksheet, ByVal addr As String) As String
    CellRef = "'" & Replace(s.Name, "'", "''") & "'!" & s.Range(addr).Address
End Function

' Card look for a chart: white, light border, hidden data plotted, square top (the title band sits on it).
Private Sub StyleChart(ByVal co As ChartObject)
    On Error Resume Next
    co.RoundedCorners = False
    co.Placement = xlFreeFloating
    SoftShadow co.ShapeRange
    With co.Chart
        .PlotVisibleOnly = False                         ' the data is in hidden columns
        .DisplayBlanksAs = xlZero
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.ForeColor.RGB = CLR_LINE
        .PlotArea.Format.Fill.Visible = msoFalse
        .Axes(xlValue).HasMajorGridlines = True
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 232, 240)
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .Axes(xlValue).Format.Line.Visible = msoFalse
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(203, 213, 225)
        .ChartArea.Font.Color = RGB(51, 65, 85)
        .ChartArea.Font.Size = 10
    End With
End Sub

' Positions the dashboard (App_HomeLayout). region "top" = cards, charts and the due list (under the
' kit's quick links), "bottom" = the big action buttons. Returns the next free y.
Public Function Dash_Layout(ByVal s As Worksheet, ByVal region As String, ByVal x0 As Double, _
                            ByVal y As Double, ByVal w As Double) As Double
    Dim ids As Variant, n As Long, perRow As Long, i As Long, cw As Double, x As Double, yy As Double
    Dim c1 As Double, r0 As Long, nDue As Long, fr As Variant, k As Long, k2 As Variant, recon As Boolean
    On Error Resume Next
    If region = "bottom" Then
        ids = Dash_ActionIds()
        n = 0
        For Each k2 In ids
            s.Shapes("act_" & k2).Visible = IIf(App_TileVisible(CStr(k2)), msoTrue, msoFalse)
            If s.Shapes("act_" & k2).Visible Then n = n + 1
        Next k2
        If n = 0 Then Dash_Layout = y: Exit Function
        cw = (w - (n - 1) * 14) / n
        i = 0
        For Each k2 In ids
            If s.Shapes("act_" & k2).Visible Then
                PlaceShape s, "act_" & k2, x0 + i * (cw + 14), y, cw, ACT_H
                i = i + 1
            End If
        Next k2
        Dash_Layout = y + ACT_H + 14
        Exit Function
    End If
    ' --- KPI cards: four per row on a normal screen
    For Each k2 In AllKpiIds()                          ' cards not used for this society type are hidden
        s.Shapes("kpi_" & k2).Visible = msoFalse
        s.Shapes("kpii_" & k2).Visible = msoFalse
    Next k2
    ids = Dash_KpiIds()
    For Each k2 In ids
        s.Shapes("kpi_" & k2).Visible = msoTrue
        s.Shapes("kpii_" & k2).Visible = msoTrue
    Next k2
    n = UBound(ids) + 1
    perRow = Int((w + GAP) / (KPI_MINW + GAP))
    If perRow > 4 Then perRow = 4
    If perRow < 2 Then perRow = 2
    cw = (w - (perRow - 1) * GAP) / perRow
    For i = 0 To n - 1
        x = x0 + (i Mod perRow) * (cw + GAP)
        yy = y + (i \ perRow) * (KPI_H + GAP)
        PlaceShape s, "kpi_" & ids(i), x, yy, cw, KPI_H
        PlaceShape s, "kpii_" & ids(i), x + 13, yy + (KPI_H - 46) / 2, 46, 46
    Next i
    y = y + ((n + perRow - 1) \ perRow) * (KPI_H + GAP) + 8
    ' --- warning line, only when the books do not reconcile (Dash_Refresh shows / hides it)
    recon = s.Shapes("dash_recon").Visible
    If recon Then
        PlaceShape s, "dash_recon", x0, y, w, 28
        y = y + 28 + GAP
    End If
    ' --- charts under their title bands: side by side, or one above the other on narrow screens
    If w >= 760 Then
        c1 = Int((w - GAP) * 0.62)
        PlaceShape s, "dash_ch1_hdr", x0, y, c1, BAND_H
        PlaceShape s, "chtCollect", x0, y + BAND_H, c1, CHART_H
        PlaceShape s, "dash_ch2_hdr", x0 + c1 + GAP, y, w - GAP - c1, BAND_H
        PlaceShape s, "chtAgeing", x0 + c1 + GAP, y + BAND_H, w - GAP - c1, CHART_H
        y = y + BAND_H + CHART_H + 18
    Else
        PlaceShape s, "dash_ch1_hdr", x0, y, w, BAND_H
        PlaceShape s, "chtCollect", x0, y + BAND_H, w, CHART_H
        y = y + BAND_H + CHART_H + GAP
        PlaceShape s, "dash_ch2_hdr", x0, y, w, BAND_H
        PlaceShape s, "chtAgeing", x0, y + BAND_H, w, CHART_H
        y = y + BAND_H + CHART_H + 18
    End If
    ' --- due list: title band, then the table in cells B:G from the first row under it
    PlaceShape s, "dash_due_hdr", x0, y, w, BAND_H
    With s.Shapes("dash_due_total")
        .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
        .TextFrame2.AutoSize = msoAutoSizeNone
        .Height = 22
        .Left = x0 + w - .Width - 10: .Top = y + (BAND_H - 22) / 2
    End With
    y = y + BAND_H
    r0 = 6
    Do While s.Rows(r0).Top < y And r0 < 500
        r0 = r0 + 1
    Loop
    s.Range("AG1").Value2 = r0
    ' columns B:G share the content width: no., loan no., member no., name, mobile, amount
    fr = Array(0.07, 0.15, 0.15, 0.31, 0.16, 0.16)
    For k = 0 To 5
        SetColPoints s, 2 + k, w * fr(k)
    Next k
    nDue = CLng(Val(s.Range("AG2").Value2))
    If nDue < 1 Then nDue = 1
    Dash_Layout = s.Rows(r0 + nDue + 1).Top + 14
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
    Dim coll As Object, expn As Object, a As Variant, b() As Double, par As Double, cashbank As Currency
    Dim monthColl As Double, target As Double, rows() As Variant, n As Long, c As Collection
    Dim r0 As Long, hdr As Range, body As Range, agg As Object, dueAmt As Double, wasRecon As Boolean
    Dim handCash As Double, sv As Object, okRecon As Boolean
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
    ' --- chart texts in the screen language, title bands
    On Error Resume Next
    With s.ChartObjects("chtCollect").Chart
        .PlotVisibleOnly = False
        .HasTitle = False
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .Legend.Font.Name = fn
        .Legend.Font.Size = 10.5
        .Axes(xlCategory).TickLabels.Font.Name = fn
    End With
    With s.ChartObjects("chtAgeing").Chart
        .PlotVisibleOnly = False
        .HasTitle = False
        .ChartArea.Font.Name = fn
        .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
        .Axes(xlCategory).TickLabels.Font.Name = fn
        For i = 1 To 5                                   ' green (current) to red (over 180 days)
            .SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = Choose(i, RGB(22, 163, 74), RGB(132, 204, 22), _
                RGB(245, 158, 11), RGB(249, 115, 22), RGB(220, 38, 38))
        Next i
    End With
    Dim co As ChartObject
    For Each co In s.ChartObjects                      ' charts take the new cell values now
        co.Chart.Refresh                               ' (with screen updating off they could stay stale)
    Next co
    BandText s, "dash_ch1_hdr", "1F4CA", T("dash.chart1"), fn
    BandText s, "dash_ch2_hdr", "23F1", T("dash.chart2"), fn
    On Error GoTo EH
    ' --- KPI cards: name (small, grey) and figure (large, bold)
    monthColl = NzNum(coll(MonthKey(Date)))
    target = Val(Setting_Get("MonthlyCollectionTarget", "0"))
    Set agg = Dash_Agg(Date)                            ' one pass over the ledger
    cashbank = CCur(agg("cbBal"))
    Set d = NewDict()
    d("members") = FmtNum(Mem_Count("Active"))
    d("sharecap") = FmtMoney(Shr_TotalCapital(), False, 0)
    If Partner_IsEnabled() Then d("partners") = FmtMoney(Partner_TotalCapital(Date), False, 0)
    d("disbursed") = FmtMoney(Dash_Disbursed(Date, DP_MONTH), False, 0)
    d("pending") = FmtNum(Wf_PendingCount())
    d("savings") = FmtMoney(Sav_GrandTotal(), False, 0)
    d("loans") = FmtMoney(Loan_TotalOutstanding(), False, 0)
    d("par") = Format$(par, "0.0") & "%"
    d("collection") = FmtMoney(monthColl, False, 0) & IIf(target > 0, " / " & FmtMoney(target, False, 0), "")
    handCash = Dash_Bal(agg, Acc_For("CASH"))           ' the CASH role account; bank = every other cash/bank account
    d("cash") = FmtMoney(handCash, False, 0)
    d("bank") = FmtMoney(cashbank - handCash, False, 0)
    Set sv = Dash_Savings(Date)
    d("dps") = FmtNum(sv("DPS")(0)) & "  |  " & FmtMoney(sv("DPS")(1), False, 0)
    d("fdr") = FmtNum(sv("FDR")(0)) & "  |  " & FmtMoney(sv("FDR")(1), False, 0)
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
                .Paragraphs(1).Font.Size = 11
                .Paragraphs(1).Font.Bold = msoFalse
                .Paragraphs(1).Font.Fill.ForeColor.RGB = CLR_MUTED
                .Paragraphs(2).Font.Size = 18
                .Paragraphs(2).Font.Bold = msoTrue
                .Paragraphs(2).Font.Fill.ForeColor.RGB = CLR_NAVY
                If k = "par" Then .Paragraphs(2).Font.Fill.ForeColor.RGB = IIf(par > 5, CLR_ERR, CLR_OK)
            End With
        End If
    Next k
    ' --- warning line: only when cash + bank do not reconcile (the layout leaves room for it)
    On Error Resume Next
    okRecon = Dash_ReconOK(agg)
    With s.Shapes("dash_recon")
        wasRecon = .Visible
        .Visible = IIf(okRecon, msoFalse, msoTrue)
        .TextFrame2.TextRange.Text = UniChar("26A0") & "  " & T("dash.recon.bad") & "  " & FmtMoney(agg("cbBal")) & " / " & _
            FmtMoney(agg("cbIn") - agg("cbOut"))
        .TextFrame2.TextRange.Font.Name = fn
        .TextFrame2.TextRange.Font.NameComplexScript = fn
    End With
    ' --- big action buttons: icon above the name
    For Each k In Dash_ActionIds()
        Set shp = Nothing
        Set shp = s.Shapes("act_" & k)
        If Not shp Is Nothing Then
            shp.TextFrame2.TextRange.Text = UniChar(ActIcon(CStr(k))) & vbCr & T("act." & k)
            With shp.TextFrame2.TextRange
                .Font.Name = fn: .Font.NameComplexScript = fn
                .Font.Size = 13: .Font.Bold = msoTrue
                .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                With .Paragraphs(1).Font
                    .Name = "Segoe UI Symbol": .NameComplexScript = "Segoe UI Symbol"
                    .Size = 18: .Bold = msoFalse
                End With
            End With
            shp.Fill.Transparency = IIf(Act_Enabled(CStr(k)), 0, 0.5)
        End If
    Next k
    On Error GoTo EH
    ' --- today's due list: a table under its title band (first row in AG1, set by Dash_Layout)
    r0 = CLng(Val(s.Range("AG1").Value2))
    If r0 < 6 Then r0 = 60
    With s.Range("B6:H400")
        .Clear
        .Interior.Color = CLR_BG
    End With
    Set c = TodayDue()
    For i = 1 To c.Count
        dueAmt = dueAmt + NzNum(c(i)(4))
    Next i
    BandText s, "dash_due_hdr", "1F4C5", T("dash.duetoday"), fn
    On Error Resume Next
    With s.Shapes("dash_due_total").TextFrame2.TextRange
        .Text = UniChar("1F465") & "  " & TF("dash.duetotal", FmtNum(c.Count), FmtMoney(dueAmt, False, 0))
        .Font.Name = fn: .Font.NameComplexScript = fn
        .Characters(1, 2).Font.Name = "Segoe UI Symbol"
    End With
    On Error GoTo EH
    Set hdr = s.Range(s.Cells(r0, 2), s.Cells(r0, 7))
    hdr.Value2 = Array(T("rpt.no"), T("rpt.loanno"), T("rpt.memberno"), T("rpt.name"), T("rpt.mobile"), T("rpt.amount"))
    With hdr
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Font.Size = 11
        .Interior.Color = CLR_PRIMARY
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
    End With
    s.Cells(r0, 7).HorizontalAlignment = xlRight
    n = 0
    For i = 1 To c.Count
        If i > 28 Then Exit For
        s.Cells(r0 + i, 2).Value2 = IIf(UseBnDigits(), ToBnDigits(CStr(i)), i)
        s.Range(s.Cells(r0 + i, 3), s.Cells(r0 + i, 7)).Value2 = c(i)
        n = n + 1
    Next i
    If n = 0 Then
        s.Cells(r0 + 1, 2).Value2 = T("dash.nodue")
        s.Cells(r0 + 1, 2).Font.Italic = True
        s.Cells(r0 + 1, 2).Font.Color = CLR_MUTED
    End If
    Set body = s.Range(s.Cells(r0 + 1, 2), s.Cells(r0 + IIf(n = 0, 1, n), 7))
    With body
        .Interior.Color = RGB(255, 255, 255)
        .Font.Size = 11
        .Font.Color = CLR_TEXT
        .VerticalAlignment = xlCenter
    End With
    If n > 0 Then
        s.Range(s.Cells(r0 + 1, 2), s.Cells(r0 + n, 4)).HorizontalAlignment = xlCenter
        s.Range(s.Cells(r0 + 1, 5), s.Cells(r0 + n, 6)).IndentLevel = 1
    End If
    On Error Resume Next
    body.Borders(xlEdgeBottom).Color = CLR_LINE
    body.Borders(xlEdgeLeft).Color = CLR_LINE
    body.Borders(xlEdgeRight).Color = CLR_LINE
    If n > 1 Then body.Borders(xlInsideHorizontal).Color = CLR_LINE
    body.Borders(xlInsideVertical).Color = CLR_LINE
    On Error GoTo EH
    For i = 2 To n Step 2                                ' zebra rows
        s.Range(s.Cells(r0 + i, 2), s.Cells(r0 + i, 7)).Interior.Color = RGB(239, 246, 255)
    Next i
    s.Range(s.Cells(r0, 2), s.Cells(r0 + IIf(n = 0, 1, n), 7)).RowHeight = 23
    s.Range(s.Cells(r0 + 1, 7), s.Cells(r0 + 30, 7)).NumberFormat = MoneyNumberFormat()
    s.Range(s.Cells(r0 + 1, 7), s.Cells(r0 + 30, 7)).HorizontalAlignment = xlRight
    s.Range(s.Cells(r0, 2), s.Cells(r0 + 30, 8)).Font.Name = fn
    s.Range("AG2").Value2 = IIf(n = 0, 1, n)
    ' the warning line came or went: lay the page out again; else only the parts under the list move
    If wasRecon <> Not okRecon Then
        Home_Layout True
    Else
        Home_PlaceFooter s.Rows(r0 + IIf(n = 0, 1, n) + 1).Top + 14
    End If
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

' Title band text: white icon + bold title.
Private Sub BandText(ByVal s As Worksheet, ByVal nm As String, ByVal icon As String, ByVal title As String, ByVal fn As String)
    Dim ic As String
    On Error Resume Next
    ic = UniChar(icon)
    With s.Shapes(nm).TextFrame2.TextRange
        .Text = ic & "  " & title
        .Font.Name = fn: .Font.NameComplexScript = fn
        .Font.Size = 12.5: .Font.Bold = msoTrue
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Characters(1, Len(ic)).Font.Name = "Segoe UI Symbol"
    End With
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
