Attribute VB_Name = "modCollect"
'===============================================================================
' modCollect - field collection by officer and/or group (area) for a date.
' v1.8.0: every society type; members due under their own frequency (loan instalment,
' loan arrears, compulsory savings, DPS) come from Fld_DueRows (modField).
' The entry sheet (rptCollect) shows a live grand total; only the three "collected"
' columns are unlocked. "Post" turns every filled row into a normal receipt through
' Rcpt_Post (one receipt per member, credited to the chosen officer), writes the receipt
' number back, and never posts a row twice. Everything reaches the ledger in one run.
' v2.1.0: for a field officer (Settings > FieldEntryApproval) each row goes to the Admin's approval
' list instead (modFieldApproval); the status column says "Waiting for approval <PendingID>".
'===============================================================================
Option Explicit

Private Const R0 As Long = 8          ' first data row on rptCollect
Private Const C_MEMID As Long = 1, C_NO As Long = 2, C_NAME As Long = 3, C_LOANID As Long = 4, C_LOANNO As Long = 5
Private Const C_LOANDUE As Long = 6, C_SAVID As Long = 7, C_SAVDUE As Long = 8, C_DPSID As Long = 9, C_DPSDUE As Long = 10
Private Const C_LOANPAID As Long = 11, C_SAVPAID As Long = 12, C_DPSPAID As Long = 13, C_STATUS As Long = 14

' Rows for the printable sheet: MemberNo, Name, Mobile, LoanNo, Instalment, Arrears, Savings, DPS, Total, "", ""
Public Function Coll_SheetRows(ByVal areaID As String, ByVal d As Date, Optional ByVal officerID As String = "") As Variant
    Dim e As Variant, r() As Variant, i As Long
    e = Fld_DueRows(officerID, areaID, d, True)
    If IsEmpty(e) Then Exit Function
    ReDim r(1 To UBound(e, 1), 1 To 11)
    For i = 1 To UBound(e, 1)
        r(i, 1) = e(i, FD_NO): r(i, 2) = e(i, FD_NAME): r(i, 3) = e(i, FD_MOBILE): r(i, 4) = e(i, FD_LOANNO)
        r(i, 5) = e(i, FD_EMI): r(i, 6) = e(i, FD_ARREAR): r(i, 7) = e(i, FD_SAVDUE): r(i, 8) = e(i, FD_DPSDUE)
        r(i, 9) = e(i, FD_TOTAL)
    Next i
    Coll_SheetRows = r
End Function

' Builds the bulk-entry sheet for an officer and/or area and a date.
Public Sub Coll_PrepareEntry(ByVal areaID As String, ByVal d As Date, Optional ByVal officerID As String = "")
    Dim s As Worksheet, e As Variant, n As Long, h As Variant, ar As Object, shp As Shape, i As Long, r() As Variant, cap As String
    Dim c As Variant
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("COLLECT") Then Exit Sub
    If Sec_Role() = ROLE_COLLECTOR And LenB(officerID) = 0 Then officerID = Fld_MyStaffID()
    Set s = WS("rptCollect")
    Set ar = Nothing
    If LenB(areaID) > 0 Then Set ar = Data_GetRecord("tblAreas", areaID)
    Application.ScreenUpdating = False
    Sheet_Unprotect s
    s.Cells.Clear
    For Each shp In s.Shapes: shp.Delete: Next shp
    s.Cells.Font.Name = UI_Font(): s.Cells.Font.Size = 11
    cap = T("rptn.collentry")
    If Not ar Is Nothing Then cap = cap & " - " & NzStr(ar("AreaName"))
    If LenB(officerID) > 0 Then cap = cap & " - " & Fld_OfficerName(officerID)
    s.Range("B1").Value2 = cap
    s.Range("B1").Font.Bold = True: s.Range("B1").Font.Size = 14
    s.Range("B2").Value2 = T("rpt.date"): s.Range("C2").Value2 = CDbl(d): s.Range("C2").NumberFormat = "dd-mm-yyyy"
    s.Range("B3").Value2 = T("coll.hint")
    s.Range("A2").Value2 = areaID: s.Range("A3").Value2 = officerID
    h = Array("MemberID", T("rpt.memberno"), T("rpt.name"), "LoanID", T("rpt.loanno"), T("rpt.loandue"), "SavAccID", _
              T("rpt.savingsdue"), "DpsID", T("rpt.dpsdue"), T("coll.loanpaid"), T("coll.savpaid"), T("coll.dpspaid"), T("rpt.status"))
    s.Range(s.Cells(R0 - 1, 1), s.Cells(R0 - 1, C_STATUS)).Value2 = h
    With s.Range(s.Cells(R0 - 1, 1), s.Cells(R0 - 1, C_STATUS))
        .Font.Bold = True: .Interior.Color = RGB(31, 74, 107): .Font.Color = vbWhite: .WrapText = True
    End With
    e = Fld_DueRows(officerID, areaID, d, False)
    If Not IsEmpty(e) Then
        n = UBound(e, 1)
        ReDim r(1 To n, 1 To C_STATUS)
        For i = 1 To n
            r(i, C_MEMID) = e(i, FD_MEMID): r(i, C_NO) = e(i, FD_NO): r(i, C_NAME) = e(i, FD_NAME)
            r(i, C_LOANID) = e(i, FD_LOANID): r(i, C_LOANNO) = e(i, FD_LOANNO)
            r(i, C_LOANDUE) = NzNum(e(i, FD_EMI)) + NzNum(e(i, FD_ARREAR))
            r(i, C_SAVID) = e(i, FD_SAVID): r(i, C_SAVDUE) = e(i, FD_SAVDUE)
            r(i, C_DPSID) = e(i, FD_DPSID): r(i, C_DPSDUE) = e(i, FD_DPSDUE)
        Next i
        s.Range(s.Cells(R0, C_NO), s.Cells(R0 + n - 1, C_NO)).NumberFormat = "@"
        s.Range(s.Cells(R0, 1), s.Cells(R0 + n - 1, C_STATUS)).Value2 = r
        s.Range(s.Cells(R0, C_LOANDUE), s.Cells(R0 + n - 1, C_DPSPAID)).NumberFormat = MoneyNumberFormat()
        With s.Range(s.Cells(R0, C_LOANPAID), s.Cells(R0 + n - 1, C_DPSPAID))
            .Locked = False
            .Interior.Color = RGB(255, 249, 230)
        End With
        s.Range(s.Cells(R0 - 1, 1), s.Cells(R0 + n - 1, C_STATUS)).Borders.LineStyle = xlContinuous
        ' grand totals (live formulas over the entry columns)
        s.Cells(R0 - 3, C_LOANNO).Value2 = T("coll.grandtotal")
        s.Cells(R0 - 3, C_LOANNO).Font.Bold = True
        For Each c In Array(C_LOANDUE, C_SAVDUE, C_DPSDUE, C_LOANPAID, C_SAVPAID, C_DPSPAID)
            s.Cells(R0 - 3, CLng(c)).Formula = "=SUM(" & s.Range(s.Cells(R0, CLng(c)), s.Cells(R0 + n - 1, CLng(c))).Address(False, False) & ")"
            s.Cells(R0 - 3, CLng(c)).NumberFormat = MoneyNumberFormat()
            s.Cells(R0 - 3, CLng(c)).Font.Bold = True
        Next c
        s.Cells(R0 - 2, C_LOANPAID).Value2 = T("coll.alltotal")
        s.Cells(R0 - 2, C_SAVPAID).Formula = "=SUM(" & s.Range(s.Cells(R0 - 3, C_LOANPAID), s.Cells(R0 - 3, C_DPSPAID)).Address(False, False) & ")"
        s.Cells(R0 - 2, C_SAVPAID).NumberFormat = MoneyNumberFormat()
        s.Cells(R0 - 2, C_SAVPAID).Font.Bold = True: s.Cells(R0 - 2, C_LOANPAID).Font.Bold = True
        s.Range(s.Cells(R0 - 3, C_LOANDUE), s.Cells(R0 - 2, C_DPSPAID)).Interior.Color = RGB(232, 245, 233)
    End If
    s.Columns(C_MEMID).Hidden = True: s.Columns(C_LOANID).Hidden = True: s.Columns(C_SAVID).Hidden = True
    s.Columns(C_DPSID).Hidden = True
    s.Columns(C_NAME).ColumnWidth = 26: s.Columns(C_STATUS).ColumnWidth = 30: s.Columns(C_LOANNO).ColumnWidth = 12
    For Each c In Array(C_LOANDUE, C_SAVDUE, C_DPSDUE, C_LOANPAID, C_SAVPAID, C_DPSPAID)
        s.Columns(CLng(c)).ColumnWidth = 11
    Next c
    Set shp = s.Shapes.AddShape(msoShapeRoundedRectangle, s.Range("K1").Left, s.Range("K1").Top, 170, 34)
    shp.Name = "btnPostCollect": shp.OnAction = "Coll_PostEntry"
    shp.Fill.ForeColor.RGB = RGB(46, 158, 92): shp.Line.Visible = msoFalse
    shp.TextFrame2.TextRange.Text = T("coll.post")
    shp.TextFrame2.TextRange.Font.Name = UI_Font(): shp.TextFrame2.TextRange.Font.Bold = msoTrue
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
    Sheet_ProtectLater s
    s.EnableSelection = xlUnlockedCells
    s.Visible = xlSheetVisible
    s.Activate
    Application.ScreenUpdating = True
End Sub

' Posts the filled rows (one receipt per member). Already posted rows are skipped.
Public Sub Coll_PostEntry()
    Dim s As Worksheet, last As Long, r As Long, lp As Double, sp As Double, dp As Double, ok As Boolean, hdr As Object
    Dim lines As Collection, rid As String, d As Date, posted As Long, failed As Long, mark As String, tot As Double
    Dim waits As Boolean, pmark As String, st As String
    On Error GoTo EH
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("COLLECT") Then Exit Sub
    Set s = WS("rptCollect")
    If Not IsNumeric(s.Range("C2").Value2) Then Exit Sub
    d = CDate(s.Range("C2").Value2)
    mark = T("coll.posted")
    pmark = T("fa.mark")
    waits = Fa_Required()
    last = s.Cells(s.Rows.Count, C_NO).End(xlUp).Row
    For r = R0 To last
        st = NzStr(s.Cells(r, C_STATUS).Value2)
        If Left$(st, Len(mark)) <> mark And Left$(st, Len(pmark)) <> pmark Then
            tot = tot + NzNum(s.Cells(r, C_LOANPAID).Value2) + NzNum(s.Cells(r, C_SAVPAID).Value2) + NzNum(s.Cells(r, C_DPSPAID).Value2)
        End If
    Next r
    If Not UI_Confirm(TF("coll.confirm2", FmtDate(d), FmtMoney(tot))) Then Exit Sub
    For r = R0 To last
        st = NzStr(s.Cells(r, C_STATUS).Value2)
        If Left$(st, Len(mark)) <> mark And Left$(st, Len(pmark)) <> pmark Then
            lp = ParseAmount(NzStr(s.Cells(r, C_LOANPAID).Text), ok): If Not ok Then lp = -1
            sp = ParseAmount(NzStr(s.Cells(r, C_SAVPAID).Text), ok): If Not ok Then sp = -1
            dp = ParseAmount(NzStr(s.Cells(r, C_DPSPAID).Text), ok): If Not ok Then dp = -1
            If lp < 0 Or sp < 0 Or dp < 0 Then
                s.Cells(r, C_STATUS).Value2 = T("set.err.number"): failed = failed + 1
            ElseIf lp + sp + dp > 0 Then
                Set lines = New Collection
                If lp > 0 Then lines.Add Rcpt_NewLine("Loan", lp, NzStr(s.Cells(r, C_LOANID).Value2))
                If sp > 0 Then lines.Add Rcpt_NewLine("Savings", sp, NzStr(s.Cells(r, C_SAVID).Value2))
                If dp > 0 Then lines.Add Rcpt_NewLine("Savings", dp, NzStr(s.Cells(r, C_DPSID).Value2))
                Set hdr = NewDict()
                hdr("ReceiptDate") = d: hdr("MemberID") = NzStr(s.Cells(r, C_MEMID).Value2): hdr("PayMode") = "Cash"
                hdr("Note") = T("coll.note")
                If LenB(NzStr(s.Range("A3").Value2)) > 0 Then hdr("OfficerID") = NzStr(s.Range("A3").Value2)
                On Error Resume Next
                Err.Clear
                If waits Then rid = Fa_Submit(hdr, lines) Else rid = Rcpt_Post(hdr, lines)
                If Err.Number <> 0 Then
                    s.Cells(r, C_STATUS).Value2 = Err.Description: failed = failed + 1
                ElseIf waits Then
                    s.Cells(r, C_STATUS).Value2 = pmark & " " & rid
                    s.Range(s.Cells(r, C_LOANPAID), s.Cells(r, C_DPSPAID)).Locked = True
                    posted = posted + 1
                Else
                    s.Cells(r, C_STATUS).Value2 = mark & " " & NzStr(Data_GetRecord("tblReceipts", rid)("ReceiptNo"))
                    s.Range(s.Cells(r, C_LOANPAID), s.Cells(r, C_DPSPAID)).Locked = True
                    posted = posted + 1
                End If
                On Error GoTo EH
            End If
        End If
    Next r
    If waits Then
        UI_Info TF("fa.bulkresult", posted, failed)
    Else
        UI_Info TF("coll.result", posted, failed)
    End If
    Exit Sub
EH:
    ReportError "Coll_PostEntry"
End Sub
