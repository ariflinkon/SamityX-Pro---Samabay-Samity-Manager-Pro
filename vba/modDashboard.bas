Attribute VB_Name = "modDashboard"
'===============================================================================
' modDashboard (v2.0.0) - the Home dashboard under the quick links (kit 1.5 sidebar Home):
'   KPI cards     12 white cards in rows of four: a coloured icon badge, the name and the figure;
'                 a click opens the work behind the figure (Dash_KpiClick).
'   charts        six charts in pairs, each under a dark blue title band: collection and expense (12
'                 months) | loan ageing; savings and loans growth (12 month-ends) | members (12
'                 month-ends); last 7 days collection vs disbursement | this month's collection mix.
'   due list      "instalments due today" as a table (no., loan no., member no., name, mobile, amount)
'                 under a title band with the total on the right.
'   collected     v2.2.0: "instalments collected today" under the due list (newest first, 10 rows; a
'                 button shows up to 20), same columns, total on its title band.
' A red warning line above the charts appears only when cash + bank do not reconcile.
' v2.2.0: the Google Drive backup line moved from the page to the bell in the header (App_Notifications).
' Chart data lives in the hidden columns AA:AQ of the Home sheet (PlotVisibleOnly = False, or Excel
' draws the charts empty). AG1 / AG2 keep the first row and the length of the due list; v2.2.0: AG3 rows
' of the collected list to show (10 / 20), AG4 its length, AG5 its first row, AG6:AG8 left, width and top
' of the lists (Dash_Layout), AG9 "0" when the books do not reconcile, AG10 / AG11 due today (count,
' amount), AG12 collected today (count) - the bell reads them, so it needs no ledger pass of its own. Positions come
' from Dash_Layout (called by the kit's Home layout through App_HomeLayout), so the page follows the
' window width. Read-only: works in every licence state.
' v2.0.0 removed: the five coloured hero cards, the always-on reconciliation banner and (after the first
' review) the big action buttons under the due list - the same work is in the left menu and quick links.
'===============================================================================
Option Explicit

Private Const KPI_MINW As Double = 190
Private Const KPI_H As Double = 72
Private Const CHART_H As Double = 236
Private Const BAND_H As Double = 32
Private Const GAP As Double = 12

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

' Build-time: cards, charts and title bands (called from the kit's Home build).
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
    For Each v In Array("dash_ch1_hdr", "dash_ch2_hdr", "dash_ch3_hdr", "dash_ch4_hdr", "dash_ch5_hdr", "dash_ch6_hdr", _
                        "dash_due_hdr", "dash_col_hdr")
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
    For Each v In Array("dash_due_total", "dash_col_total")  ' "total: 3 members | 5,842" on the list bands
        Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 160, 22)
        shp.Name = CStr(v)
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
    Next v
    ' v2.2.0: "show more / fewer" under the collected list (only when more than 10 were collected)
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, 0, 0, 220, 30)
    shp.Name = "dash_col_more"
    shp.OnAction = "Dash_ColMoreClick"
    shp.Adjustments.Item(1) = 0.5
    shp.Fill.ForeColor.RGB = CLR_SURFACE
    shp.Line.ForeColor.RGB = CLR_PRIMARY
    shp.Line.Weight = 1
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 12: .MarginRight = 12: .MarginTop = 0: .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextRange.Font.Size = 11: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = CLR_PRIMARY
    End With
    shp.Visible = msoFalse
    s.Range("AA1:AQ40").ClearContents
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
    ' savings and loans growth: balances at the last 12 month-ends (lines)
    s.Range("AM2:AM13").NumberFormat = "@"
    s.Range("AM1:AP1").Value2 = Array("Month", "Savings", "Loans", "Members")
    Set co = s.ChartObjects.Add(0, 0, 480, CHART_H)
    co.Name = "chtGrowth"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlLineMarkers
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AN1")
            .Values = s.Range("AN2:AN13")
            .XValues = s.Range("AM2:AM13")
            .Format.Line.ForeColor.RGB = RGB(22, 163, 74): .Format.Line.Weight = 2.5
            .MarkerStyle = xlMarkerStyleCircle: .MarkerSize = 6
            .MarkerBackgroundColor = RGB(22, 163, 74): .MarkerForegroundColor = RGB(22, 163, 74)
        End With
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AO1")
            .Values = s.Range("AO2:AO13")
            .XValues = s.Range("AM2:AM13")
            .Format.Line.ForeColor.RGB = RGB(37, 99, 235): .Format.Line.Weight = 2.5
            .MarkerStyle = xlMarkerStyleCircle: .MarkerSize = 6
            .MarkerBackgroundColor = RGB(37, 99, 235): .MarkerForegroundColor = RGB(37, 99, 235)
        End With
        .HasTitle = False
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
    End With
    StyleChart co
    ' members on the books at the last 12 month-ends (columns)
    Set co = s.ChartObjects.Add(0, 0, 320, CHART_H)
    co.Name = "chtMembers"
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .ChartType = xlColumnClustered
        With .SeriesCollection.NewSeries
            .Name = "=" & CellRef(s, "AP1")
            .Values = s.Range("AP2:AP13")
            .XValues = s.Range("AM2:AM13")
            .Format.Fill.ForeColor.RGB = RGB(13, 148, 136)
        End With
        .ChartGroups(1).GapWidth = 60
        .HasTitle = False
        .HasLegend = False
    End With
    StyleChart co
    ' last 7 days: collection vs disbursement (columns)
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
        .HasTitle = False
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
    End With
    StyleChart co
    ' this month's collection by type (bars)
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
        .HasTitle = False
        .HasLegend = False
    End With
    StyleChart co
    On Error GoTo 0
    s.Columns("AA:AQ").Hidden = True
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
' kit's quick links); "bottom" adds nothing. Returns the next free y.
Public Function Dash_Layout(ByVal s As Worksheet, ByVal region As String, ByVal x0 As Double, _
                            ByVal y As Double, ByVal w As Double) As Double
    Dim ids As Variant, n As Long, perRow As Long, i As Long, cw As Double, x As Double, yy As Double
    Dim c1 As Double, fr As Variant, k As Long, k2 As Variant, recon As Boolean
    On Error Resume Next
    If region = "bottom" Then Dash_Layout = y: Exit Function     ' v2.0.0: no big buttons (same work is in the menu)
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
    ' --- charts in pairs under their title bands: side by side, or one above the other on narrow screens
    For Each k2 In Array(Array("1", "chtCollect", "2", "chtAgeing"), Array("3", "chtGrowth", "4", "chtMembers"), _
                         Array("5", "cht7Day", "6", "chtMix"))
        If w >= 760 Then
            c1 = Int((w - GAP) * 0.6)
            PlaceShape s, "dash_ch" & k2(0) & "_hdr", x0, y, c1, BAND_H
            PlaceShape s, k2(1), x0, y + BAND_H, c1, CHART_H
            PlaceShape s, "dash_ch" & k2(2) & "_hdr", x0 + c1 + GAP, y, w - GAP - c1, BAND_H
            PlaceShape s, k2(3), x0 + c1 + GAP, y + BAND_H, w - GAP - c1, CHART_H
            y = y + BAND_H + CHART_H + 18
        Else
            PlaceShape s, "dash_ch" & k2(0) & "_hdr", x0, y, w, BAND_H
            PlaceShape s, k2(1), x0, y + BAND_H, w, CHART_H
            y = y + BAND_H + CHART_H + GAP
            PlaceShape s, "dash_ch" & k2(2) & "_hdr", x0, y, w, BAND_H
            PlaceShape s, k2(3), x0, y + BAND_H, w, CHART_H
            y = y + BAND_H + CHART_H + 18
        End If
    Next k2
    ' --- the two lists (due today, collected today): tables in cells B:G under their title bands
    s.Range("AG6").Value2 = x0: s.Range("AG7").Value2 = w: s.Range("AG8").Value2 = y
    ' columns B:G share the content width: no., loan no., member no., name, mobile, amount
    fr = Array(0.07, 0.15, 0.15, 0.31, 0.16, 0.16)
    For k = 0 To 5
        SetColPoints s, 2 + k, w * fr(k)
    Next k
    Dash_Layout = PlaceLists(s)
End Function

' v2.2.0: places the due list band, the collected list band under the due table and the more / fewer
' button under the collected table, from AG6:AG8 and the list lengths (AG2, AG4). Writes the first
' table rows to AG1 and AG5. Returns the y under the lists.
Private Function PlaceLists(ByVal s As Worksheet) As Double
    Dim x0 As Double, w As Double, y As Double, r0 As Long, r1 As Long, nDue As Long, nCol As Long
    On Error Resume Next
    x0 = Val(s.Range("AG6").Value2): w = Val(s.Range("AG7").Value2): y = Val(s.Range("AG8").Value2)
    If w <= 0 Then PlaceLists = y: Exit Function
    PlaceShape s, "dash_due_hdr", x0, y, w, BAND_H
    BandPill s, "dash_due_total", x0 + w, y
    r0 = FirstRowAt(s, y + BAND_H)
    s.Range("AG1").Value2 = r0
    nDue = CLng(Val(s.Range("AG2").Value2))
    If nDue < 1 Then nDue = 1
    y = s.Rows(r0 + nDue + 1).Top + 18
    PlaceShape s, "dash_col_hdr", x0, y, w, BAND_H
    BandPill s, "dash_col_total", x0 + w, y
    r1 = FirstRowAt(s, y + BAND_H)
    s.Range("AG5").Value2 = r1
    nCol = CLng(Val(s.Range("AG4").Value2))
    If nCol < 1 Then nCol = 1
    y = s.Rows(r1 + nCol + 1).Top + 14
    If s.Shapes("dash_col_more").Visible Then
        With s.Shapes("dash_col_more")
            .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
            .TextFrame2.AutoSize = msoAutoSizeNone
            .Height = 30
            .Left = x0 + w - .Width: .Top = y - 4
        End With
        y = y + 34
    End If
    PlaceLists = y
End Function

' First sheet row whose top is at or under y (the tables start right under their title bands).
Private Function FirstRowAt(ByVal s As Worksheet, ByVal y As Double) As Long
    Dim r As Long
    r = 6
    Do While s.Rows(r).Top < y And r < 1000
        r = r + 1
    Loop
    FirstRowAt = r
End Function

' White total pill on the right end of a title band (right edge xr, band top y).
Private Sub BandPill(ByVal s As Worksheet, ByVal nm As String, ByVal xr As Double, ByVal y As Double)
    On Error Resume Next
    With s.Shapes(nm)
        .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
        .TextFrame2.AutoSize = msoAutoSizeNone
        .Height = 22
        .Left = xr - .Width - 10: .Top = y + (BAND_H - 22) / 2
    End With
End Sub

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
    Dim monthColl As Double, target As Double, rows() As Variant
    Dim agg As Object, wasRecon As Boolean
    Dim handCash As Double, sv As Object, okRecon As Boolean, nField As Long
    Dim gS() As Double, gL() As Double, gM() As Double, dc As Object, dd As Object, mix As Object, dy As Date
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
    ' --- growth (AM:AP), last 7 days (AH:AJ) and this month's collection mix (AK:AL)
    Dash_Growth Date, gS, gL, gM
    ReDim rows(1 To 12, 1 To 4)
    For i = 1 To 12
        rows(i, 1) = s.Cells(1 + i, 27).Value2
        rows(i, 2) = RoundHalfUp(gS(i), 0): rows(i, 3) = RoundHalfUp(gL(i), 0): rows(i, 4) = gM(i)
    Next i
    s.Range("AM2:AM13").NumberFormat = "@"
    s.Range("AM2:AP13").Value2 = rows
    s.Range("AM1:AP1").Value2 = Array(T("dash.month"), T("dash.g.savings"), T("dash.g.loans"), T("dash.g.members"))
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
    i = 2
    For Each k In Array("LoanPrincipal", "LoanSC", "LoanSavings", "Savings", "Share", "LoanFee", "Bill", "Other")
        s.Cells(i, 37).Value2 = T("rcpt.lt." & k)
        s.Cells(i, 38).Value2 = RoundHalfUp(NzNum(mix(k)), 0)
        i = i + 1
    Next k
    s.Range("AK1:AL1").Value2 = Array(T("rpt.particulars"), T("rpt.amount"))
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
    For Each k In Array("chtGrowth", "chtMembers", "cht7Day", "chtMix")
        With s.ChartObjects(CStr(k)).Chart
            .PlotVisibleOnly = False
            .HasTitle = False
            .ChartArea.Font.Name = fn
            .ChartArea.Format.TextFrame2.TextRange.Font.NameComplexScript = fn
            .Axes(xlCategory).TickLabels.Font.Name = fn
            If .HasLegend Then .Legend.Font.Name = fn: .Legend.Font.Size = 10.5
            If k = "chtMembers" Then                ' narrow chart: every 2nd month, so the names stay on one line
                .Axes(xlCategory).TickLabelSpacing = 2
            End If
        End With
    Next k
    Dim co As ChartObject
    For Each co In s.ChartObjects                      ' charts take the new cell values now
        co.Chart.Refresh                               ' (with screen updating off they could stay stale)
    Next co
    BandText s, "dash_ch1_hdr", "1F4CA", T("dash.chart1"), fn
    BandText s, "dash_ch2_hdr", "23F1", T("dash.chart2"), fn
    BandText s, "dash_ch3_hdr", "1F4C8", T("dash.chart5"), fn
    BandText s, "dash_ch4_hdr", "1F465", T("dash.chart6"), fn
    BandText s, "dash_ch5_hdr", "1F4C5", T("dash.chart3"), fn
    BandText s, "dash_ch6_hdr", "1F4B0", T("dash.chart4"), fn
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
    nField = Fa_PendingCount()                          ' v2.1.0: field collections waiting for the Admin
    d("pending") = FmtNum(Wf_PendingCount())
    If nField > 0 Then d("pending") = d("pending") & "  |  " & TF("dash.fieldwait", FmtNum(nField))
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
                .Paragraphs(1).Font.Size = 11 * UI_TextScale()
                .Paragraphs(1).Font.Bold = msoFalse
                .Paragraphs(1).Font.Fill.ForeColor.RGB = CLR_MUTED
                .Paragraphs(2).Font.Size = 18
                .Paragraphs(2).Font.Bold = msoTrue
                .Paragraphs(2).Font.Fill.ForeColor.RGB = CLR_NAVY
                If k = "par" Then .Paragraphs(2).Font.Fill.ForeColor.RGB = IIf(par > 5, CLR_ERR, CLR_OK)
                If k = "pending" And nField > 0 Then .Paragraphs(2).Font.Fill.ForeColor.RGB = CLR_ERR   ' badge: field work waits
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
    s.Range("AG9").Value2 = IIf(okRecon, "1", "0")      ' for the bell (App_Notifications)
    On Error GoTo EH
    ' --- v2.2.0: today's due list and today's collected list (DrawLists), then the parts below
    DrawLists s, fn
    ' the warning line came or went: lay the page out again; else only the parts under the lists move
    If wasRecon <> Not okRecon Then
        Home_Layout True
    Else
        Home_PlaceFooter PlaceLists(s)
    End If
    Home_NotesRefresh                                   ' v2.2.0: count on the bell in the header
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

' v2.2.0: the two lists under the charts. Due today (up to 28 rows) and collected today (newest first,
' AG3 rows: 10, or 20 after "show more"); both with their totals on the title band. The bands are placed
' again after each table, because the collected list starts under the due table.
Private Sub DrawLists(ByVal s As Worksheet, ByVal fn As String)
    Dim c As Collection, cc As Collection, i As Long, dueAmt As Double, colAmt As Double, lim As Long, n As Long
    With s.Range("B6:H500")
        .Clear
        .Interior.Color = CLR_BG
    End With
    Set c = TodayDue()
    For i = 1 To c.Count
        dueAmt = dueAmt + NzNum(c(i)(4))
    Next i
    Set cc = TodayCollected()
    For i = 1 To cc.Count
        colAmt = colAmt + NzNum(cc(i)(4))
    Next i
    s.Range("AG10").Value2 = c.Count: s.Range("AG11").Value2 = dueAmt: s.Range("AG12").Value2 = cc.Count
    lim = CLng(Val(s.Range("AG3").Value2))
    If lim <> 20 Then lim = 10
    BandText s, "dash_due_hdr", "1F4C5", T("dash.duetoday"), fn
    BandText s, "dash_col_hdr", "2705", T("dash.coltoday"), fn
    TotalPill s, "dash_due_total", TF("dash.duetotal", FmtNum(c.Count), FmtMoney(dueAmt, False, 0)), fn
    TotalPill s, "dash_col_total", TF("dash.coltotal", FmtNum(cc.Count), FmtMoney(colAmt, False, 0)), fn
    On Error Resume Next
    With s.Shapes("dash_col_more")
        .Visible = IIf(cc.Count > 10, msoTrue, msoFalse)
        If lim = 20 Then
            .TextFrame2.TextRange.Text = ChrW$(&H25B2) & "  " & TF("dash.colless", FmtNum(10))
        Else
            .TextFrame2.TextRange.Text = ChrW$(&H25BC) & "  " & TF("dash.colmore", FmtNum(20))
        End If
        .TextFrame2.TextRange.Font.Name = fn: .TextFrame2.TextRange.Font.NameComplexScript = fn
        .TextFrame2.TextRange.Characters(1, 1).Font.Name = "Segoe UI Symbol"
    End With
    On Error GoTo 0
    n = c.Count: If n > 28 Then n = 28
    s.Range("AG2").Value2 = IIf(n = 0, 1, n)
    n = cc.Count: If n > lim Then n = lim
    s.Range("AG4").Value2 = IIf(n = 0, 1, n)
    PlaceLists s                                         ' first rows of both tables (AG1, AG5)
    DrawTable s, CLng(Val(s.Range("AG1").Value2)), c, 28, T("dash.nodue"), fn
    PlaceLists s                                         ' the due table's rows are 23 pt now
    DrawTable s, CLng(Val(s.Range("AG5").Value2)), cc, lim, T("dash.nocol"), fn
End Sub

' One list as a table in B:G from row r0: header row (no., loan no., member no., name, mobile, amount),
' then up to maxN rows of items Array(loan no., member no., name, mobile, amount); zebra rows.
Private Sub DrawTable(ByVal s As Worksheet, ByVal r0 As Long, ByVal c As Collection, ByVal maxN As Long, _
                      ByVal emptyText As String, ByVal fn As String)
    Dim hdr As Range, body As Range, i As Long, n As Long
    If r0 < 6 Then r0 = 60
    Set hdr = s.Range(s.Cells(r0, 2), s.Cells(r0, 7))
    hdr.Value2 = Array(T("rpt.no"), T("rpt.loanno"), T("rpt.memberno"), T("rpt.name"), T("rpt.mobile"), T("rpt.amount"))
    With hdr
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Font.Size = 11 * UI_TextScale()
        .Interior.Color = CLR_PRIMARY
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
    End With
    s.Cells(r0, 7).HorizontalAlignment = xlRight
    For i = 1 To c.Count
        If i > maxN Then Exit For
        s.Cells(r0 + i, 2).Value2 = IIf(UseBnDigits(), ToBnDigits(CStr(i)), i)
        s.Range(s.Cells(r0 + i, 3), s.Cells(r0 + i, 6)).NumberFormat = "@"     ' keep the 0 of 0002 / 01711...
        s.Range(s.Cells(r0 + i, 3), s.Cells(r0 + i, 7)).Value2 = c(i)
        n = n + 1
    Next i
    If n = 0 Then
        s.Cells(r0 + 1, 2).Value2 = emptyText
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
    On Error GoTo 0
    For i = 2 To n Step 2                                ' zebra rows
        s.Range(s.Cells(r0 + i, 2), s.Cells(r0 + i, 7)).Interior.Color = RGB(239, 246, 255)
    Next i
    s.Range(s.Cells(r0, 2), s.Cells(r0 + IIf(n = 0, 1, n), 7)).RowHeight = 23
    s.Range(s.Cells(r0 + 1, 7), s.Cells(r0 + IIf(n = 0, 1, n), 7)).NumberFormat = MoneyNumberFormat()
    s.Range(s.Cells(r0 + 1, 7), s.Cells(r0 + IIf(n = 0, 1, n), 7)).HorizontalAlignment = xlRight
    s.Range(s.Cells(r0, 2), s.Cells(r0 + IIf(n = 0, 1, n), 8)).Font.Name = fn
End Sub

Private Sub TotalPill(ByVal s As Worksheet, ByVal nm As String, ByVal txt As String, ByVal fn As String)
    On Error Resume Next
    With s.Shapes(nm).TextFrame2.TextRange
        .Text = UniChar("1F465") & "  " & txt
        .Font.Name = fn: .Font.NameComplexScript = fn
        .Characters(1, 2).Font.Name = "Segoe UI Symbol"
    End With
End Sub

' v2.2.0: "show more" / "show fewer" under the collected list: 10 <-> 20 rows, only the lists are drawn again.
Public Sub Dash_ColMoreClick()
    Dim s As Worksheet
    On Error GoTo EH
    Set s = WS("shHome")
    If s Is Nothing Then Exit Sub
    gDataBusy = gDataBusy + 1
    Sheet_Unprotect s
    Application.ScreenUpdating = False
    s.Range("AG3").Value2 = IIf(Val(s.Range("AG3").Value2) = 20, 10, 20)
    DrawLists s, UI_Font()
    Home_PlaceFooter PlaceLists(s)
    Application.ScreenUpdating = True
    If gDataBusy > 0 Then gDataBusy = gDataBusy - 1
    Sheet_ProtectLater s
    Exit Sub
EH:
    Application.ScreenUpdating = True
    If gDataBusy > 0 Then gDataBusy = gDataBusy - 1
    Sheet_ProtectLater s
    ReportError "Dash_ColMoreClick"
End Sub

' v2.2.0: loan instalments collected today, one row per receipt and loan, newest first: Array(loan no.,
' member no., name, mobile, amount). Instalment = principal + interest + penalty + the loan's savings part
' (receipt lines LoanPrincipal, LoanSC, Penalty, LoanSavings); void receipts and field collections still
' waiting for the Admin are not in it. A Collector sees the members of the own area only.
Private Function TodayCollected() As Collection
    Dim c As New Collection, h As Variant, a As Variant, i As Long, today As Object, amt As Object, order As New Collection
    Dim loans As Object, rid As String, k As Variant, p() As String, m As Object, nm As String, lnNo As String, mid_ As String
    Dim cR As Long, cT As Long, cA As Long, cV As Long, cRef As Long
    Set today = NewDict(): Set amt = NewDict(): Set loans = NewDict()
    h = Data_GetAll("tblReceipts")
    If IsEmpty(h) Then Set TodayCollected = c: Exit Function
    For i = 1 To UBound(h, 1)
        If NzNum(h(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then
            If NzNum(h(i, Data_Col("tblReceipts", "ReceiptDate"))) = CDbl(Date) Then today(NzStr(h(i, 1))) = i
        End If
    Next i
    If today.Count = 0 Then Set TodayCollected = c: Exit Function
    a = Data_GetAll("tblReceiptLines")
    If IsEmpty(a) Then Set TodayCollected = c: Exit Function
    cR = Data_Col("tblReceiptLines", "ReceiptID"): cT = Data_Col("tblReceiptLines", "LineType")
    cA = Data_Col("tblReceiptLines", "Amount"): cV = Data_Col("tblReceiptLines", "IsVoid")
    cRef = Data_Col("tblReceiptLines", "RefID")
    For i = 1 To UBound(a, 1)
        rid = NzStr(a(i, cR))
        If today.Exists(rid) And NzNum(a(i, cV)) = 0 Then
            Select Case NzStr(a(i, cT))
                Case "LoanPrincipal", "LoanSC", "Penalty", "LoanSavings"
                    k = rid & "|" & NzStr(a(i, cRef))
                    If Not amt.Exists(k) Then order.Add k
                    amt(k) = NzNum(amt(k)) + NzNum(a(i, cA))
            End Select
        End If
    Next i
    If order.Count = 0 Then Set TodayCollected = c: Exit Function
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            loans(NzStr(a(i, 1))) = Array(NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
        Next i
    End If
    For i = order.Count To 1 Step -1                    ' newest receipt first
        p = Split(order(i), "|")
        lnNo = "": mid_ = NzStr(h(today(p(0)), Data_Col("tblReceipts", "MemberID")))
        If loans.Exists(p(1)) Then lnNo = loans(p(1))(0): mid_ = loans(p(1))(1)
        Set m = Mem_Get(mid_)
        If Not m Is Nothing Then
            If Sec_Role() <> ROLE_COLLECTOR Or NzStr(m("AreaID")) = Sec_AreaID() Or LenB(Sec_AreaID()) = 0 Then
                nm = NzStr(m("NameBn"))
                If Lang_Current() = "en" And LenB(NzStr(m("NameEn"))) > 0 Then nm = NzStr(m("NameEn"))
                c.Add Array(lnNo, NzStr(m("MemberNo")), nm, NzStr(m("Mobile")), RoundHalfUp(amt(order(i)), 2))
            End If
        End If
    Next i
    Set TodayCollected = c
End Function

' Title band text: white icon + bold title.
Private Sub BandText(ByVal s As Worksheet, ByVal nm As String, ByVal icon As String, ByVal title As String, ByVal fn As String)
    Dim ic As String
    On Error Resume Next
    ic = UniChar(icon)
    With s.Shapes(nm).TextFrame2.TextRange
        .Text = ic & "  " & title
        .Font.Name = fn: .Font.NameComplexScript = fn
        .Font.Size = 12.5 * UI_TextScale(): .Font.Bold = msoTrue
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
