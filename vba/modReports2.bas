Attribute VB_Name = "modReports2"
'===============================================================================
' modReports2 (v1.8.0) - reports added in v1.8.0. Same engine as modReports (Rpt_*:
' A4, print preview, PDF and Excel from the report picker). Figures are read from the
' ledger and the sub-ledgers; nothing is typed. Officer / group filters arrive as
' "" (all) or an ID (report picker OPT:officer / OPT:area).
'===============================================================================
Option Explicit

Private Function OptOf(ByVal d As Object, ByVal kind As String) As String
    If d.Exists("OPT_" & kind) Then OptOf = NzStr(d("OPT_" & kind))
End Function

Private Function FilterText(ByVal officerID As String, ByVal areaID As String) As String
    If LenB(officerID) > 0 Then FilterText = T("rp.ref.officer") & ": " & Fld_OfficerName(officerID)
    If LenB(areaID) > 0 Then FilterText = FilterText & IIf(LenB(FilterText) > 0, "  |  ", "") & T("rp.ref.area") & ": " & AreaNm(areaID)
End Function

Private Function AreaNm(ByVal areaID As String) As String
    Dim r As Object
    If LenB(areaID) = 0 Then AreaNm = T("rpt.nogroup"): Exit Function
    Set r = Data_GetRecord("tblAreas", areaID)
    If r Is Nothing Then AreaNm = areaID Else AreaNm = NzStr(r("AreaName"))
End Function

Private Function Sub2(ByVal a As String, ByVal b As String) As String
    Sub2 = a
    If LenB(b) > 0 Then Sub2 = a & "  |  " & b
End Function

'=== Field ===========================================================================
' Printable collection sheet (officer / group / date): every member due under their frequency.
Public Sub R_CollectionSheet2(ByVal d As Object)
    Dim off As String, ar As String
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    If Sec_Role() = ROLE_COLLECTOR And LenB(off) = 0 Then off = Fld_MyStaffID()
    Rpt_Begin T("rptn.collsheet"), Sub2(FmtDate(d("D2")), FilterText(off, ar)), True
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.mobile", "rpt.loanno", "rpt.instalment", "rpt.arrears", "rpt.savingsdue", _
                    "rpt.dpsdue", "rpt.total", "rpt.collected", "rpt.signature"), _
              Coll_SheetRows(ar, d("D2"), off), "T,T,T,T,M,M,M,M,M,T,T", "5,6,7,8,9"
    Rpt_Finish
End Sub

' Arrears follow-up / defaulter list: overdue loans with phone, days late, missed instalments,
' amount due and the latest follow-up note and promise.
Public Sub R_FollowUpList(ByVal d As Object)
    Dim a As Variant, i As Long, c As New Collection, lid As String, mid_ As String, days As Long, od As Double
    Dim fu As Object, off As String, ar As String, outP As Double, isBad As Boolean, note As String, prom As Variant
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    a = Data_Select("tblLoans", "Status", "Active")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            lid = NzStr(a(i, 1)): mid_ = NzStr(a(i, Data_Col("tblLoans", "MemberID")))
            If Fld_InScope(mid_, off, ar) Then
                days = Loan_DaysOverdue(lid, d("D2"), od)
                If days > 0 Then
                    isBad = Loan_IsBad(lid, d("D2"), days, outP)
                    Set fu = Fld_LastFollowUp(lid)
                    note = "": prom = Empty
                    If Not fu Is Nothing Then note = NzStr(fu("Note")): prom = fu("PromiseDate")
                    days = Loan_DaysOverdue(lid, d("D2"), od)
                    c.Add Array(Mem_No(mid_), Mem_Name(mid_), NzStr(Mem_Get(mid_)("Mobile")), NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), _
                        days, Fld_MissedCount(lid, d("D2")), Loan_DueNow(lid, d("D2")), IIf(isBad, T("btn.yes"), ""), _
                        note, prom, Fld_OfficerName(Mem_Officer(mid_)))
                End If
            End If
        Next i
    End If
    Rpt_Begin T("rptn.followup"), Sub2(TF("rpt.asof", FmtDate(d("D2"))), FilterText(off, ar)), True
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.mobile", "rpt.loanno", "rpt.days", "rpt.missed", "rpt.amountdue", _
                    "rpt.defaulter", "rpt.note", "rpt.promise", "rpt.officer"), _
              Rpt_Sort(Rpt_CollToArray(c, 11), 5), "T,T,T,T,I,I,M,T,T,D,T", "7"
    Rpt_Finish
End Sub

' Officer report: assigned members, loans, outstanding, target, collection, achievement, dues,
' overdue amount and defaulters for a period.
Public Sub R_OfficerReport(ByVal d1 As Date, ByVal d2 As Date)
    Dim st As Object, k As Variant, c As New Collection, v As Variant
    Set st = Fld_OfficerStats(d1, d2)
    For Each k In st.Keys
        If Sec_Role() <> ROLE_COLLECTOR Or CStr(k) = Fld_MyStaffID() Then
            v = st(k)
            c.Add Array(v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7), v(8), v(9))
        End If
    Next k
    Rpt_Begin T("rptn.officer"), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.officer", "rpt.members", "rpt.loans", "rpt.outstanding", "rpt.target", "rpt.collection", _
                    "rpt.achievement", "rpt.duenow", "rpt.overdue", "rpt.defaulters"), _
              Rpt_CollToArray(c, 10), "T,I,I,M,M,M,N,M,M,I", "2,3,4,5,6,8,9,10"
    Rpt_Finish
End Sub

' Recovery periods: target vs loan recovery collected in each period.
Public Sub R_RecoveryPeriods()
    Dim a As Variant, i As Long, c As New Collection, got As Double, tg As Double, pct As Variant
    a = Data_GetAll("tblRecoveryPeriods")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblRecoveryPeriods", "IsVoid"))) = 0 Then
                got = Fld_RecoveryCollected(CDate(a(i, Data_Col("tblRecoveryPeriods", "FromDate"))), CDate(a(i, Data_Col("tblRecoveryPeriods", "ToDate"))))
                tg = NzNum(a(i, Data_Col("tblRecoveryPeriods", "TargetAmount")))
                pct = Empty                                ' IIf evaluates both branches: a zero target divided by 0
                If tg > 0 Then pct = RoundHalfUp(got / tg * 100#, 1)
                c.Add Array(NzStr(a(i, Data_Col("tblRecoveryPeriods", "Title"))), a(i, Data_Col("tblRecoveryPeriods", "FromDate")), _
                    a(i, Data_Col("tblRecoveryPeriods", "ToDate")), tg, got, pct)
            End If
        Next i
    End If
    Rpt_Begin T("rptn.recovery")
    Rpt_Table Array("rpt.title", "rpt.from", "rpt.to", "rpt.target", "rpt.collection", "rpt.achievement"), _
              Rpt_CollToArray(c, 6), "T,D,D,M,M,N", "4,5"
    Rpt_Finish
End Sub

Public Sub R_SurveyLog(ByVal d1 As Date, ByVal d2 As Date, ByVal d As Object)
    Dim a As Variant, i As Long, c As New Collection, dt As Double, off As String
    off = OptOf(d, "officer")
    a = Data_GetAll("tblSurveyLog")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblSurveyLog", "SurveyDate")))
            If NzNum(a(i, Data_Col("tblSurveyLog", "IsVoid"))) = 0 And dt >= CDbl(d1) And dt <= CDbl(d2) And _
               (LenB(off) = 0 Or NzStr(a(i, Data_Col("tblSurveyLog", "OfficerID"))) = off) Then
                c.Add Array(dt, Fld_OfficerName(NzStr(a(i, Data_Col("tblSurveyLog", "OfficerID")))), _
                    Mem_No(NzStr(a(i, Data_Col("tblSurveyLog", "MemberID")))) & " " & Mem_Name(NzStr(a(i, Data_Col("tblSurveyLog", "MemberID")))), _
                    IIf(NzNum(a(i, Data_Col("tblSurveyLog", "Visited"))) <> 0, T("btn.yes"), T("btn.no")), _
                    NzStr(a(i, Data_Col("tblSurveyLog", "Finding"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.survey"), Sub2(Rpt_Period(d1, d2), FilterText(off, "")), True
    Rpt_Table Array("rpt.date", "rpt.officer", "rpt.member", "rpt.visited", "rpt.finding"), Rpt_Sort(Rpt_CollToArray(c, 5), 1), "D,T,T,T,T"
    Rpt_Finish
End Sub

'=== Accounting ======================================================================
' Daily top sheet: cash in hand opening, receipts and payments by source, closing; bank balances.
Public Sub R_TopSheet(ByVal asOf As Date)
    Dim agg As Object, c As New Collection, k As Variant, cb As Variant, i As Long, b As New Collection, tin As Double, tout As Double
    Set agg = Dash_Agg(asOf)
    For Each k In Array("bank", "partner", "savings", "loan", "fees", "shares", "income", "expense", "profitpaid", "other")
        If NzNum(agg("cashIn")(k)) <> 0 Or NzNum(agg("cashOut")(k)) <> 0 Then
            c.Add Array(T("dash.grp." & k), RoundHalfUp(NzNum(agg("cashIn")(k)), 2), RoundHalfUp(NzNum(agg("cashOut")(k)), 2))
            tin = tin + NzNum(agg("cashIn")(k)): tout = tout + NzNum(agg("cashOut")(k))
        End If
    Next k
    cb = Acc_List("CASHBANK")
    If Not IsEmpty(cb) Then
        For i = 0 To UBound(cb, 1)
            b.Add Array(CStr(cb(i, 1)), Dash_Bal(agg, CStr(cb(i, 0))))
        Next i
    End If
    Rpt_Begin T("rptn.topsheet"), FmtDate(asOf)
    Rpt_Pairs Array(T("dash.cash.open"), agg("cashOpen")), , "M"
    Rpt_Table Array("rpt.particulars", "rpt.cashin", "rpt.cashout"), Rpt_CollToArray(c, 3), "T,M,M", "2,3", T("dash.sec.cash")
    Rpt_Pairs Array(T("dash.cash.close"), agg("cashClose"), T("rpt.check"), _
                    IIf(Abs(agg("cashOpen") + tin - tout - agg("cashClose")) < 0.01, T("diag.ok"), T("dash.recon.bad"))), , "M"
    Rpt_Table Array("rpt.bankaccount", "rpt.balance"), Rpt_CollToArray(b, 2), "T,M", "2", T("dash.sec.bank")
    Rpt_Finish
End Sub

' Receipts & payments for a period: opening cash + bank, receipts and payments by account, closing.
Public Sub R_ReceiptsPayments(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, vch As Object, cashV As Object, cA As Long, cD As Long, cDr As Long, cCr As Long, cV As Long
    Dim k As String, rc As Object, py As Object, opening As Currency, closing As Currency, cb As Variant, x As Variant
    Dim c1 As New Collection, c2 As New Collection
    Set cashV = NewDict(): Set rc = NewDict(): Set py = NewDict()
    cb = Acc_List("CASHBANK")
    If Not IsEmpty(cb) Then
        For i = 0 To UBound(cb, 1)
            opening = opening + Acc_Balance(CStr(cb(i, 0)), d1 - 1)
            closing = closing + Acc_Balance(CStr(cb(i, 0)), d2)
        Next i
    End If
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit"): cV = Data_Col("tblVoucherLines", "VoucherID")
        For i = 1 To UBound(a, 1)                       ' vouchers in the period that touch cash / bank
            If NzNum(a(i, cD)) >= CDbl(d1) And NzNum(a(i, cD)) <= CDbl(d2) Then
                If Acc_IsCashBank(NzStr(a(i, cA))) Then cashV(NzStr(a(i, cV))) = 1
            End If
        Next i
        For i = 1 To UBound(a, 1)
            If cashV.Exists(NzStr(a(i, cV))) Then
                k = NzStr(a(i, cA))
                If Not Acc_IsCashBank(k) Then
                    If NzNum(a(i, cCr)) > 0 Then rc(k) = NzNum(rc(k)) + NzNum(a(i, cCr))
                    If NzNum(a(i, cDr)) > 0 Then py(k) = NzNum(py(k)) + NzNum(a(i, cDr))
                End If
            End If
        Next i
    End If
    For Each x In rc.Keys: c1.Add Array(CStr(x), Acc_Name(CStr(x)), RoundHalfUp(rc(x), 2)): Next x
    For Each x In py.Keys: c2.Add Array(CStr(x), Acc_Name(CStr(x)), RoundHalfUp(py(x), 2)): Next x
    Rpt_Begin T("rptn.rp"), Rpt_Period(d1, d2)
    Rpt_Pairs Array("rpt.openingcashbank", CDbl(opening)), , "M"
    Rpt_Table Array("rpt.code", "rpt.receipts", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c1, 3), 1), "T,T,M", "3", T("rpt.receipts")
    Rpt_Table Array("rpt.code", "rpt.payments", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c2, 3), 1), "T,T,M", "3", T("rpt.payments")
    Rpt_Pairs Array("rpt.closingcashbank", CDbl(closing)), , "M"
    Rpt_Finish
End Sub

' Monthly statement: per month in the range - collection, disbursement, income, expense, net profit,
' cash + bank at month end.
Public Sub R_MonthlyStatement(ByVal d1 As Date, ByVal d2 As Date)
    Dim m As Date, me_ As Date, c As New Collection, agg As Object, dc As Object, k As Variant, coll As Double, cnt As Long
    m = DateSerial(Year(d1), Month(d1), 1)
    Set dc = Dash_DailyCollection(d1, d2)
    Do While m <= d2
        me_ = DateSerial(Year(m), Month(m) + 1, 0)
        If me_ > d2 Then me_ = d2
        Set agg = Dash_Agg(me_)
        coll = 0
        For Each k In dc.Keys
            If CLng(k) >= CLng(m) And CLng(k) <= CLng(me_) Then coll = coll + dc(k)
        Next k
        c.Add Array(MonthKey(m), RoundHalfUp(coll, 2), Dash_Disbursed(me_, DP_MONTH, cnt), Dash_TypeTotal(agg, "Income", DP_MONTH), _
                    Dash_TypeTotal(agg, "Expense", DP_MONTH), Dash_NetProfit(agg, DP_MONTH), agg("cbBal"))
        m = DateAdd("m", 1, m)
    Loop
    Rpt_Begin T("rptn.monthly"), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.month", "rpt.collection", "rpt.disbursed", "rpt.totalincome", "rpt.totalexpense", "rpt.netprofit", _
                    "rpt.closingcashbank"), Rpt_CollToArray(c, 7), "T,M,M,M,M,M,M", "2,3,4,5,6"
    Rpt_Finish
End Sub

' Group statement: per group (area) - members, savings, loans outstanding, overdue, collection in the period.
Public Sub R_GroupStatement(ByVal d1 As Date, ByVal d2 As Date)
    Dim ar As Variant, i As Long, c As New Collection, a As Variant, j As Long, mid_ As String, g As Object, v As Variant
    Dim key As String, days As Long, outP As Double, rc As Variant, dt As Double
    Set g = NewDict()
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            If NzStr(a(j, Data_Col("tblMembers", "Status"))) = "Active" And NzNum(a(j, Data_Col("tblMembers", "IsVoid"))) = 0 Then
                mid_ = NzStr(a(j, 1)): key = NzStr(a(j, Data_Col("tblMembers", "AreaID")))
                If g.Exists(key) Then v = g(key) Else v = Array(0#, 0#, 0#, 0#, 0#)
                v(0) = v(0) + 1
                v(1) = v(1) + Sav_MemberTotal(mid_)
                v(2) = v(2) + Loan_MemberOutstanding(mid_)
                g(key) = v
            End If
        Next j
    End If
    a = Data_Select("tblLoans", "Status", "Active")
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            If Loan_IsBad(NzStr(a(j, 1)), d2, days, outP) Then
                key = NzStr(Data_GetRecord("tblMembers", NzStr(a(j, Data_Col("tblLoans", "MemberID"))))("AreaID"))
                If g.Exists(key) Then v = g(key): v(3) = v(3) + outP: g(key) = v
            End If
        Next j
    End If
    rc = Data_GetAll("tblReceipts")
    If Not IsEmpty(rc) Then
        For j = 1 To UBound(rc, 1)
            dt = NzNum(rc(j, Data_Col("tblReceipts", "ReceiptDate")))
            If NzNum(rc(j, Data_Col("tblReceipts", "IsVoid"))) = 0 And dt >= CDbl(d1) And dt <= CDbl(d2) Then
                key = NzStr(rc(j, Data_Col("tblReceipts", "AreaID")))
                If g.Exists(key) Then v = g(key): v(4) = v(4) + NzNum(rc(j, Data_Col("tblReceipts", "TotalAmount"))): g(key) = v
            End If
        Next j
    End If
    For Each ar In g.Keys
        v = g(ar)
        c.Add Array(AreaNm(CStr(ar)), v(0), _
                    RoundHalfUp(v(1), 2), RoundHalfUp(v(2), 2), RoundHalfUp(v(3), 2), RoundHalfUp(v(4), 2))
    Next ar
    Rpt_Begin T("rptn.group"), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.area", "rpt.members", "rpt.savingstotal", "rpt.outstanding", "rpt.overdue", "rpt.collection"), _
              Rpt_Sort(Rpt_CollToArray(c, 6), 1), "T,I,M,M,M,M", "2,3,4,5,6"
    Rpt_Finish
End Sub

' Members' balance sheet: every active member's shares, savings by product, loan, net position.
Public Sub R_MemberBalances(ByVal d As Object)
    Dim a As Variant, i As Long, c As New Collection, mid_ As String, s(1 To 4) As Double, acc As Variant, j As Long, p As String
    Dim off As String, ar As String, lo As Double, sh As Double
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            mid_ = NzStr(a(i, 1))
            If NzStr(a(i, Data_Col("tblMembers", "Status"))) = "Active" And NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 Then
                If Fld_InScope(mid_, off, ar) Then
                    Erase s
                    acc = Data_Select("tblSavingsAcc", "MemberID", mid_)
                    If Not IsEmpty(acc) Then
                        For j = 1 To UBound(acc, 1)
                            p = NzStr(acc(j, Data_Col("tblSavingsAcc", "Product")))
                            Select Case p
                                Case "Compulsory": s(1) = s(1) + Sav_Balance(NzStr(acc(j, 1)), d("D2"))
                                Case "Voluntary": s(2) = s(2) + Sav_Balance(NzStr(acc(j, 1)), d("D2"))
                                Case "DPS": s(3) = s(3) + Sav_Balance(NzStr(acc(j, 1)), d("D2"))
                                Case "FDR": s(4) = s(4) + Sav_Balance(NzStr(acc(j, 1)), d("D2"))
                            End Select
                        Next j
                    End If
                    lo = Loan_MemberOutstanding(mid_): sh = Shr_Amount(mid_)
                    c.Add Array(NzStr(a(i, Data_Col("tblMembers", "MemberNo"))), Mem_Name(mid_), sh, s(1), s(2), s(3), s(4), lo, _
                                RoundHalfUp(sh + s(1) + s(2) + s(3) + s(4) - lo, 2))
                End If
            End If
        Next i
    End If
    Rpt_Begin T("rptn.membal"), Sub2(TF("rpt.asof", FmtDate(d("D2"))), FilterText(off, ar)), True
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.shares", ListLabel("SavingsProduct", "Compulsory"), _
                    ListLabel("SavingsProduct", "Voluntary"), "DPS", "FDR", "rpt.loanout", "rpt.net"), _
              Rpt_CollToArray(c, 9), "T,T,M,M,M,M,M,M,M", "3,4,5,6,7,8,9"
    Rpt_Finish
End Sub

'=== MIS =============================================================================
' Date-wise collection: per day - receipts, count, loan, savings, other.
Public Sub R_DateCollection(ByVal d1 As Date, ByVal d2 As Date, ByVal d As Object)
    Dim h As Variant, i As Long, g As Object, k As Variant, v As Variant, c As New Collection, dt As Double, off As String, ar As String
    Dim ln As Variant, rid As String, inScope As Object, lt As String
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    Set g = NewDict(): Set inScope = NewDict()
    h = Data_GetAll("tblReceipts")
    If Not IsEmpty(h) Then
        For i = 1 To UBound(h, 1)
            dt = Int(NzNum(h(i, Data_Col("tblReceipts", "ReceiptDate"))))
            If NzNum(h(i, Data_Col("tblReceipts", "IsVoid"))) = 0 And dt >= CDbl(d1) And dt <= CDbl(d2) Then
                If (LenB(off) = 0 Or NzStr(h(i, Data_Col("tblReceipts", "OfficerID"))) = off) And _
                   (LenB(ar) = 0 Or NzStr(h(i, Data_Col("tblReceipts", "AreaID"))) = ar) Then
                    inScope(NzStr(h(i, 1))) = dt
                    If g.Exists(CStr(dt)) Then v = g(CStr(dt)) Else v = Array(0#, 0#, 0#, 0#, 0#)
                    v(0) = v(0) + 1: v(1) = v(1) + NzNum(h(i, Data_Col("tblReceipts", "TotalAmount")))
                    g(CStr(dt)) = v
                End If
            End If
        Next i
    End If
    ln = Data_GetAll("tblReceiptLines")
    If Not IsEmpty(ln) Then
        For i = 1 To UBound(ln, 1)
            rid = NzStr(ln(i, Data_Col("tblReceiptLines", "ReceiptID")))
            If inScope.Exists(rid) And NzNum(ln(i, Data_Col("tblReceiptLines", "IsVoid"))) = 0 Then
                v = g(CStr(inScope(rid))): lt = NzStr(ln(i, Data_Col("tblReceiptLines", "LineType")))
                Select Case lt
                    Case "LoanPrincipal", "LoanSC", "Penalty": v(2) = v(2) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                    Case "Savings", "LoanSavings": v(3) = v(3) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                    Case Else: v(4) = v(4) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                End Select
                g(CStr(inScope(rid))) = v
            End If
        Next i
    End If
    For Each k In g.Keys
        v = g(k)
        c.Add Array(CDbl(k), v(0), RoundHalfUp(v(1), 2), RoundHalfUp(v(2), 2), RoundHalfUp(v(3), 2), RoundHalfUp(v(4), 2))
    Next k
    Rpt_Begin T("rptn.datecoll"), Sub2(Rpt_Period(d1, d2), FilterText(off, ar)), True
    Rpt_Table Array("rpt.date", "rpt.count", "rpt.total", "rpt.loans", "rpt.savingstotal", "rpt.other"), _
              Rpt_Sort(Rpt_CollToArray(c, 6), 1), "D,I,M,M,M,M", "2,3,4,5,6"
    Rpt_Finish
End Sub

' One-page member statement: profile, nominees, balances, loans and the officer.
Public Sub R_MemberSummary(ByVal memberID As String, ByVal asOf As Date)
    Dim m As Object, a As Variant, i As Long, c As New Collection, l As Variant, acc As Variant
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.memsummary"), NzStr(m("MemberNo")) & " - " & Mem_Name(memberID) & "  |  " & TF("rpt.asof", FmtDate(asOf))
    Rpt_Pairs Array("mem.FatherOrHusband", NzStr(m("FatherOrHusband")), "mem.Mobile", NzStr(m("Mobile")), "mem.NID", NzStr(m("NID")), _
                    T("rpt.age"), NzStr(Mem_Age(memberID, asOf)), "mem.PresentAddress", NzStr(m("PresentAddress")), _
                    T("hdr.OfficerID"), Fld_OfficerName(Mem_Officer(memberID)), "rpt.status", ListLabel("MemberStatus", NzStr(m("Status"))), _
                    T("hdr.PassbookNo"), NzStr(m("PassbookNo")))
    a = Data_Select("tblNominees", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            c.Add Array(NzStr(a(i, Data_Col("tblNominees", "Name"))), ListLabel("Relation", NzStr(a(i, Data_Col("tblNominees", "Relation")))), _
                        NzStr(a(i, Data_Col("tblNominees", "Mobile"))), NzNum(a(i, Data_Col("tblNominees", "SharePct"))))
        Next i
        Rpt_Table Array("rpt.name", "rpt.relation", "rpt.mobile", "rpt.sharepct"), Rpt_CollToArray(c, 4), "T,T,T,N", "", T("mem.tab.nominee")
    End If
    Set c = New Collection
    c.Add Array(T("rpt.shares"), Shr_Amount(memberID))
    acc = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If Not IsEmpty(acc) Then
        For i = 1 To UBound(acc, 1)
            c.Add Array(ListLabel("SavingsProduct", NzStr(acc(i, Data_Col("tblSavingsAcc", "Product")))) & " " & _
                        NzStr(acc(i, Data_Col("tblSavingsAcc", "AccountNo"))), Sav_Balance(NzStr(acc(i, 1)), asOf))
        Next i
    End If
    Rpt_Table Array("rpt.particulars", "rpt.balance"), Rpt_CollToArray(c, 2), "T,M", "2", T("rpt.savingstotal")
    Set c = New Collection
    l = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(l) Then
        For i = 1 To UBound(l, 1)
            c.Add Array(NzStr(l(i, Data_Col("tblLoans", "LoanNo"))), l(i, Data_Col("tblLoans", "DisburseDate")), _
                NzNum(l(i, Data_Col("tblLoans", "DisbursedAmount"))), Loan_OutstandingPrincipal(NzStr(l(i, 1))), _
                Loan_DueNow(NzStr(l(i, 1)), asOf), ListLabel("LoanStatus", NzStr(l(i, Data_Col("tblLoans", "Status")))))
        Next i
    End If
    Rpt_Table Array("rpt.loanno", "rpt.disbursed", "rpt.amount", "rpt.outstanding", "rpt.duenow", "rpt.status"), _
              Rpt_CollToArray(c, 6), "T,D,M,M,M,T", "", T("rpt.loans")
    Rpt_Finish
End Sub

' Monthly loan monitor: per month - loans disbursed (count, amount), principal and interest
' collected, outstanding and overdue at month end.
Public Sub R_LoanMonitor(ByVal d1 As Date, ByVal d2 As Date)
    Dim m As Date, me_ As Date, c As New Collection, mix As Object, cnt As Long, amt As Double, grp() As Double, bad As Double, bc As Long
    m = DateSerial(Year(d1), Month(d1), 1)
    Do While m <= d2
        me_ = DateSerial(Year(m), Month(m) + 1, 0)
        If me_ > d2 Then me_ = d2
        amt = Dash_Disbursed(me_, DP_MONTH, cnt)
        Set mix = Dash_LineMix(m, me_)
        bad = Dash_BadLoans(me_, bc, grp)
        c.Add Array(MonthKey(m), cnt, amt, NzNum(mix("LoanPrincipal")), NzNum(mix("LoanSC")), NzNum(mix("LoanSavings")), bc, bad)
        m = DateAdd("m", 1, m)
    Loop
    Rpt_Begin T("rptn.loanmonitor"), Rpt_Period(d1, d2) & "  |  " & T("dash.outstanding") & ": " & FmtMoney(Loan_TotalOutstanding()), True
    Rpt_Table Array("rpt.month", "rpt.count", "rpt.disbursed", "rpt.principal", "rpt.sc", "rcpt.lt.LoanSavings", "rpt.defaulters", "rpt.overdue"), _
              Rpt_CollToArray(c, 8), "T,I,M,M,M,M,I,M", "2,3,4,5,6"
    Rpt_Finish
End Sub

' Membership count: by status, by account type, by group and by officer.
Public Sub R_Membership(ByVal asOf As Date)
    Dim a As Variant, i As Long, st As Object, ty As Object, ar As Object, off As Object, k As Variant, c As Collection, key As String
    Set st = NewDict(): Set ty = NewDict(): Set ar = NewDict(): Set off = NewDict()
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 And NzNum(a(i, Data_Col("tblMembers", "AdmissionDate"))) <= CDbl(asOf) Then
                key = NzStr(a(i, Data_Col("tblMembers", "Status"))): st(key) = NzNum(st(key)) + 1
                If key = "Active" Then
                    key = NzStr(a(i, Data_Col("tblMembers", "MemberType"))): ty(key) = NzNum(ty(key)) + 1
                    key = NzStr(a(i, Data_Col("tblMembers", "AreaID"))): ar(key) = NzNum(ar(key)) + 1
                    key = Mem_Officer(NzStr(a(i, 1))): off(key) = NzNum(off(key)) + 1
                End If
            End If
        Next i
    End If
    Rpt_Begin T("rptn.membership"), TF("rpt.asof", FmtDate(asOf))
    Set c = New Collection
    For Each k In st.Keys: c.Add Array(ListLabel("MemberStatus", CStr(k)), st(k)): Next k
    Rpt_Table Array("rpt.status", "rpt.count"), Rpt_CollToArray(c, 2), "T,I", "2", T("rpt.bystatus")
    Set c = New Collection
    For Each k In ty.Keys: c.Add Array(IIf(LenB(k) = 0, "-", ListLabel("MemberType", CStr(k))), ty(k)): Next k
    Rpt_Table Array("hdr.MemberType", "rpt.count"), Rpt_CollToArray(c, 2), "T,I", "2", T("rpt.bytype")
    Set c = New Collection
    For Each k In ar.Keys
        c.Add Array(AreaNm(CStr(k)), ar(k))
    Next k
    Rpt_Table Array("rpt.area", "rpt.count"), Rpt_CollToArray(c, 2), "T,I", "2", T("rpt.byarea")
    Set c = New Collection
    For Each k In off.Keys: c.Add Array(IIf(LenB(k) = 0, "-", Fld_OfficerName(CStr(k))), off(k)): Next k
    Rpt_Table Array("rpt.officer", "rpt.count"), Rpt_CollToArray(c, 2), "T,I", "2", T("rpt.byofficer")
    Rpt_Finish
End Sub

'=== Module reports ==================================================================
' DPS / FDR / savings product report: accounts (with maturity), collection, closings and profit.
Public Sub R_SavProduct(ByVal product As String, ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, tx As Variant, id As String, dt As Double, tt As String
    Dim coll As New Collection, closed As New Collection, prof As New Collection, j As Long, paid As New Collection
    If LenB(product) = 0 Then product = "DPS"
    a = Data_Select("tblSavingsAcc", "Product", product)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            id = NzStr(a(i, 1))
            c.Add Array(NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), Mem_No(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))) & " " & _
                Mem_Name(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), a(i, Data_Col("tblSavingsAcc", "OpenDate")), _
                ListLabel("Frequency", Sav_Frequency(Data_GetRecord("tblSavingsAcc", id))), NzNum(a(i, Data_Col("tblSavingsAcc", "InstAmount"))), _
                NzNum(a(i, Data_Col("tblSavingsAcc", "ProfitRatePct"))), a(i, Data_Col("tblSavingsAcc", "MaturityDate")), _
                Sav_Balance(id, d2), Sav_MaturityValue(id), ListLabel("SavStatus", NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))))
            If NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Closed" Then
                dt = NzNum(a(i, Data_Col("tblSavingsAcc", "CloseDate")))
                If dt >= CDbl(d1) And dt <= CDbl(d2) Then closed.Add Array(NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), _
                    Mem_Name(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), dt)
            End If
            tx = Data_Select("tblSavingsTxn", "SavAccID", id)
            If Not IsEmpty(tx) Then
                For j = 1 To UBound(tx, 1)
                    dt = NzNum(tx(j, Data_Col("tblSavingsTxn", "TxnDate"))): tt = NzStr(tx(j, Data_Col("tblSavingsTxn", "TxnType")))
                    If dt >= CDbl(d1) And dt <= CDbl(d2) Then
                        If tt = "Deposit" Then coll.Add Array(dt, NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount"))))
                        If tt = "Profit" Then prof.Add Array(dt, NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount"))))
                        If tt = "ProfitPay" Then paid.Add Array(dt, NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount"))))
                    End If
                Next j
            End If
        Next i
    End If
    Rpt_Begin T("rptn.savproduct") & " - " & ListLabel("SavingsProduct", product), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.accountno", "rpt.member", "rpt.opendate", "rpt.frequency", "rpt.instalment", "rpt.rate", "rpt.maturity", _
                    "rpt.balance", "rpt.maturityvalue", "rpt.status"), Rpt_CollToArray(c, 10), "T,T,D,T,M,N,D,M,M,T", "8", T("rpt.statement")
    Rpt_Table Array("rpt.date", "rpt.accountno", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(coll, 3), 1), "D,T,M", "3", T("rpt.collection")
    Rpt_Table Array("rpt.accountno", "rpt.name", "rpt.date"), Rpt_CollToArray(closed, 3), "T,T,D", "", T("rpt.closing")
    Rpt_Table Array("rpt.date", "rpt.accountno", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(prof, 3), 1), "D,T,M", "3", T("rpt.profit")
    If paid.Count > 0 Then Rpt_Table Array("rpt.date", "rpt.accountno", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(paid, 3), 1), "D,T,M", "3", T("fdr.rpt.paid")
    Rpt_Finish
End Sub

' Loan disbursement register for a period.
Public Sub R_LoanDisbursement(ByVal d1 As Date, ByVal d2 As Date, ByVal d As Object)
    Dim a As Variant, i As Long, c As New Collection, dt As Double, mid_ As String, off As String, ar As String
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblLoans", "DisburseDate")))
            mid_ = NzStr(a(i, Data_Col("tblLoans", "MemberID")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) And NzNum(a(i, Data_Col("tblLoans", "IsVoid"))) = 0 And Fld_InScope(mid_, off, ar) Then
                c.Add Array(dt, NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                    ListLabel("LoanType", NzStr(a(i, Data_Col("tblLoans", "LoanType")))), _
                    NzNum(a(i, Data_Col("tblLoans", "DisbursedAmount"))), NzNum(a(i, Data_Col("tblLoans", "ProcessingFee"))), _
                    NzNum(a(i, Data_Col("tblLoans", "InsuranceFee"))), ListLabel("Frequency", NzStr(a(i, Data_Col("tblLoans", "Frequency")))), _
                    NzNum(a(i, Data_Col("tblLoans", "Installments"))), NzNum(a(i, Data_Col("tblLoans", "InstallmentAmount"))), _
                    NzStr(a(i, Data_Col("tblLoans", "ApprovedBy"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.loandisb"), Sub2(Rpt_Period(d1, d2), FilterText(off, ar)), True
    Rpt_Table Array("rpt.date", "rpt.loanno", "rpt.member", "hdr.LoanType", "rpt.amount", "rpt.procfee", "hdr.InsuranceFee", _
                    "rpt.frequency", "rpt.instno", "rpt.instalment", "hdr.ApprovedBy"), _
              Rpt_Sort(Rpt_CollToArray(c, 11), 1), "D,T,T,T,M,M,M,T,I,M,T", "5,6,7"
    Rpt_Finish
End Sub

' Loan collection for a period: every receipt line of a loan split into principal / interest / penalty / savings.
Public Sub R_LoanCollection(ByVal d1 As Date, ByVal d2 As Date, ByVal d As Object)
    Dim h As Variant, i As Long, dates As Object, ln As Variant, g As Object, k As Variant, v As Variant, c As New Collection
    Dim rid As String, lid As String, lt As String, off As String, ar As String, l As Object
    off = OptOf(d, "officer"): ar = OptOf(d, "area")
    Set dates = NewDict(): Set g = NewDict()
    h = Data_GetAll("tblReceipts")
    If Not IsEmpty(h) Then
        For i = 1 To UBound(h, 1)
            If NzNum(h(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then dates(NzStr(h(i, 1))) = NzNum(h(i, Data_Col("tblReceipts", "ReceiptDate")))
        Next i
    End If
    ln = Data_GetAll("tblReceiptLines")
    If Not IsEmpty(ln) Then
        For i = 1 To UBound(ln, 1)
            rid = NzStr(ln(i, Data_Col("tblReceiptLines", "ReceiptID"))): lt = NzStr(ln(i, Data_Col("tblReceiptLines", "LineType")))
            Select Case lt
                Case "LoanPrincipal", "LoanSC", "Penalty", "LoanSavings"
                    If dates.Exists(rid) And NzNum(ln(i, Data_Col("tblReceiptLines", "IsVoid"))) = 0 Then
                        If dates(rid) >= CDbl(d1) And dates(rid) <= CDbl(d2) Then
                            lid = NzStr(ln(i, Data_Col("tblReceiptLines", "RefID")))
                            Set l = Data_GetRecord("tblLoans", lid)
                            If Not l Is Nothing Then
                                If Fld_InScope(NzStr(l("MemberID")), off, ar) Then
                                    If g.Exists(lid) Then v = g(lid) Else v = Array(0#, 0#, 0#, 0#)
                                    Select Case lt
                                        Case "LoanPrincipal": v(0) = v(0) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                                        Case "LoanSC": v(1) = v(1) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                                        Case "Penalty": v(2) = v(2) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                                        Case Else: v(3) = v(3) + NzNum(ln(i, Data_Col("tblReceiptLines", "Amount")))
                                    End Select
                                    g(lid) = v
                                End If
                            End If
                        End If
                    End If
            End Select
        Next i
    End If
    For Each k In g.Keys
        Set l = Data_GetRecord("tblLoans", CStr(k))
        v = g(k)
        c.Add Array(NzStr(l("LoanNo")), Mem_No(NzStr(l("MemberID"))) & " " & Mem_Name(NzStr(l("MemberID"))), _
                    RoundHalfUp(v(0), 2), RoundHalfUp(v(1), 2), RoundHalfUp(v(2), 2), RoundHalfUp(v(3), 2), _
                    RoundHalfUp(v(0) + v(1) + v(2) + v(3), 2), Loan_OutstandingPrincipal(CStr(k)))
    Next k
    Rpt_Begin T("rptn.loancoll"), Sub2(Rpt_Period(d1, d2), FilterText(off, ar)), True
    Rpt_Table Array("rpt.loanno", "rpt.member", "rpt.principal", "rpt.sc", "rpt.penalty", "rcpt.lt.LoanSavings", "rpt.total", "rpt.outstanding"), _
              Rpt_Sort(Rpt_CollToArray(c, 8), 1), "T,T,M,M,M,M,M,M", "3,4,5,6,7,8"
    Rpt_Finish
End Sub

' Insurance fund register: fees taken at disbursement and adjustments (deaths) in a period.
Public Sub R_FundRegister(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, adj As New Collection, dt As Double
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblLoans", "DisburseDate")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) And NzNum(a(i, Data_Col("tblLoans", "InsuranceFee"))) > 0 Then
                c.Add Array(dt, NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), Mem_Name(NzStr(a(i, Data_Col("tblLoans", "MemberID")))), _
                    NzNum(a(i, Data_Col("tblLoans", "InsuranceFee"))))
            End If
        Next i
    End If
    a = Data_GetAll("tblFundAdjust")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblFundAdjust", "AdjDate")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) And NzNum(a(i, Data_Col("tblFundAdjust", "IsVoid"))) = 0 Then
                adj.Add Array(dt, App_RefDisplay("loan", NzStr(a(i, Data_Col("tblFundAdjust", "LoanID")))), _
                    Mem_Name(NzStr(a(i, Data_Col("tblFundAdjust", "MemberID")))), _
                    ListLabel("FundAdjReason", NzStr(a(i, Data_Col("tblFundAdjust", "Reason")))), NzNum(a(i, Data_Col("tblFundAdjust", "Principal"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.fund"), Rpt_Period(d1, d2)
    Rpt_Pairs Array(T("rpt.openingbalance"), Fund_Balance(d1 - 1), T("rpt.closingbalance"), Fund_Balance(d2)), , "M"
    Rpt_Table Array("rpt.date", "rpt.loanno", "rpt.name", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c, 4), 1), "D,T,T,M", "4", T("dash.fund.collected")
    Rpt_Table Array("rpt.date", "rpt.loanno", "rpt.name", "hdr.Reason", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(adj, 5), 1), "D,T,T,T,M", "5", T("dash.fund.adjusted")
    Rpt_Finish
End Sub

' Partner statement: one partner (or all) - every transaction with running capital.
Public Sub R_PartnerStatement(ByVal partnerID As String, ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, dt As Double, tt As String, cap As Double, pt As Object
    Set pt = Partner_Totals(partnerID, d1 - 1)
    cap = pt("Capital")
    c.Add Array(CDbl(d1), T("rpt.opening"), Empty, Empty, cap)
    a = Data_Select("tblPartnerTxn", "PartnerID", partnerID)
    If Not IsEmpty(a) Then
        a = Rpt_Sort(a, Data_Col("tblPartnerTxn", "TxnDate"))
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblPartnerTxn", "TxnDate"))): tt = NzStr(a(i, Data_Col("tblPartnerTxn", "TxnType")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) Then
                If tt = "Invest" Then cap = cap + NzNum(a(i, Data_Col("tblPartnerTxn", "Amount")))
                If tt = "WithdrawCapital" Then cap = cap - NzNum(a(i, Data_Col("tblPartnerTxn", "Amount")))
                c.Add Array(dt, ListLabel("PartnerTxnType", tt) & " " & NzStr(a(i, Data_Col("tblPartnerTxn", "Note"))), _
                    IIf(tt = "Invest", NzNum(a(i, Data_Col("tblPartnerTxn", "Amount"))), Empty), _
                    IIf(tt <> "Invest", NzNum(a(i, Data_Col("tblPartnerTxn", "Amount"))), Empty), RoundHalfUp(cap, 2))
            End If
        Next i
    End If
    Set pt = Partner_Totals(partnerID, d2)
    Rpt_Begin T("rptn.partner") & " - " & Partner_Name(partnerID), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.date", "rpt.particulars", "rpt.invested", "rpt.withdrawn", "rpt.capital"), Rpt_CollToArray(c, 5), "D,T,M,M,M", "3,4"
    Rpt_Pairs Array(T("rpt.capital"), pt("Capital"), T("rpt.profitout"), pt("ProfitOut")), , "M"
    Rpt_Finish
End Sub

'--- v1.9.0: guarantors and references ---------------------------------------------------
' Two tables under a loan report: guarantor 1 (mandatory) / 2 (optional) and references 1 / 2.
Public Sub Rpt_LoanPartyTables(ByVal loanID As String)
    Dim p As Object, c As Collection, k As Long, g As Object, r As Object
    Set p = Loan_Parties(loanID)
    Set c = New Collection
    For k = 1 To Loan_MaxGuarantors()
        If p.Exists("G" & k) Then
            Set g = p("G" & k)
            c.Add Array(k, Loan_PartyName(g), NzStr(g("NID")), NzStr(g("Mobile")), ListLabel("Relation", NzStr(g("Relation"))), _
                        OneLine(NzStr(g("Address"))))
        ElseIf k = 1 Then
            c.Add Array(k, T("loan.notgiven"), "", "", "", "")
        End If
    Next k
    Rpt_Table Array("rpt.no", "rpt.name", "mem.NID", "rpt.mobile", "mem.NomineeRelation", "loan.address"), _
              Rpt_CollToArray(c, 6), "I,T,T,T,T,T", "", T("agr.guarantors")
    Set c = New Collection
    For k = 1 To Loan_MaxReferences()
        If p.Exists("R" & k) Then
            Set r = p("R" & k)
            c.Add Array(k, NzStr(r("Name")), NzStr(r("Mobile")), OneLine(NzStr(r("Address"))))
        End If
    Next k
    If c.Count > 0 Then
        Rpt_Table Array("rpt.no", "rpt.name", "rpt.mobile", "loan.address"), Rpt_CollToArray(c, 4), "I,T,T,T", "", T("loan.refhead")
    End If
End Sub

Private Function OneLine(ByVal s As String) As String
    s = Replace(Replace(s, vbCrLf, ", "), vbCr, ", ")
    OneLine = Trim$(Replace(s, vbLf, ", "))
End Function

' Register of guarantors and references (one row per loan; "Save as Excel" gives every
' party in its own columns). Loans applied between d1 and d2, optionally one status.
Public Sub R_LoanParties(ByVal d1 As Date, ByVal d2 As Date, ByVal status As String)
    Dim a As Variant, i As Long, c As New Collection, p As Object, row(0 To 16) As Variant, k As Long, j As Long
    Dim ad As Double, key As Variant, g As Object
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            ad = NzNum(a(i, Data_Col("tblLoans", "ApplyDate")))
            If NzNum(a(i, Data_Col("tblLoans", "IsVoid"))) = 0 And ad >= CDbl(d1) And ad <= CDbl(d2) And _
               (LenB(status) = 0 Or NzStr(a(i, Data_Col("tblLoans", "Status"))) = status) Then
                Set p = Loan_Parties(NzStr(a(i, 1)))
                For j = 0 To 16: row(j) = "": Next j
                row(0) = NzStr(a(i, Data_Col("tblLoans", "LoanNo")))
                row(1) = Mem_No(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
                row(2) = Mem_Name(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
                row(3) = ListLabel("LoanStatus", NzStr(a(i, Data_Col("tblLoans", "Status"))))
                row(4) = Loan_GuarantorCount(NzStr(a(i, 1)))
                j = 5
                For Each key In Array("G1", "G2", "R1", "R2")
                    If p.Exists(key) Then
                        Set g = p(key)
                        If Left$(key, 1) = "G" Then row(j) = Loan_PartyName(g) Else row(j) = NzStr(g("Name"))
                        row(j + 1) = NzStr(g("Mobile")): row(j + 2) = OneLine(NzStr(g("Address")))
                    End If
                    j = j + 3
                Next key
                c.Add row
                k = k + 1
            End If
        Next i
    End If
    Rpt_Begin T("rptn.loanparty"), FmtDate(d1) & " - " & FmtDate(d2) & IIf(LenB(status) > 0, "  |  " & ListLabel("LoanStatus", status), ""), True
    Rpt_Table Array("rpt.loanno", "rpt.memberno", "rpt.name", "rpt.status", "loan.gcount", _
                    "loan.col.g1name", "loan.col.g1mobile", "loan.col.g1addr", "loan.col.g2name", "loan.col.g2mobile", "loan.col.g2addr", _
                    "loan.col.r1name", "loan.col.r1mobile", "loan.col.r1addr", "loan.col.r2name", "loan.col.r2mobile", "loan.col.r2addr"), _
              Rpt_CollToArray(c, 17), "T,T,T,T,I,T,T,T,T,T,T,T,T,T,T,T,T"
    Rpt_Finish
End Sub

'=== v1.10.0: this month's FDR profit ================================================
' Every FDR that is running, matured or had profit in the month of asOf: principal, rate, payout
' cycle, profit credited in the month, profit paid in cash in the month, unpaid accrued profit,
' next cycle date, maturity date and status. postedNow >= 0 adds the result of the run that
' opened the report (cycles credited, FDRs matured).
Public Sub R_FdrMonth(ByVal asOf As Date, Optional ByVal postedNow As Long = -1, Optional ByVal maturedNow As Long = 0)
    Dim a As Variant, i As Long, j As Long, c As New Collection, id As String, tx As Variant, d1 As Date, d2 As Date
    Dim dt As Double, tt As String, cr As Double, pd As Double, unp As Double, st As String, nx As Variant
    Dim tCr As Double, tPd As Double, tUnp As Double, mid_ As String
    d1 = DateSerial(Year(asOf), Month(asOf), 1): d2 = DateSerial(Year(asOf), Month(asOf) + 1, 0)
    a = Data_Select("tblSavingsAcc", "Product", "FDR")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            id = NzStr(a(i, 1)): st = NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))
            cr = 0: pd = 0
            tx = Data_Select("tblSavingsTxn", "SavAccID", id)
            If Not IsEmpty(tx) Then
                For j = 1 To UBound(tx, 1)
                    dt = NzNum(tx(j, Data_Col("tblSavingsTxn", "TxnDate"))): tt = NzStr(tx(j, Data_Col("tblSavingsTxn", "TxnType")))
                    If dt >= CDbl(d1) And dt <= CDbl(d2) Then
                        If tt = "Profit" Then cr = cr + NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount")))
                        If tt = "ProfitPay" Then pd = pd + NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount")))
                    End If
                Next j
            End If
            If st = "Active" Or st = "Matured" Or cr <> 0 Or pd <> 0 Then
                unp = Sav_ProfitUnpaid(id, d2)
                nx = Fdr_NextCycleDate(id, IIf(d2 > Date, d2, Date))
                mid_ = NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))
                c.Add Array(NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                    Sav_Principal(id, d2), NzNum(a(i, Data_Col("tblSavingsAcc", "ProfitRatePct"))), _
                    ListLabel("ProfitMode", NzStr(a(i, Data_Col("tblSavingsAcc", "ProfitMode")))), cr, pd, unp, _
                    IIf(st = "Active", nx, Empty), a(i, Data_Col("tblSavingsAcc", "MaturityDate")), ListLabel("SavStatus", st))
                tCr = tCr + cr: tPd = tPd + pd: tUnp = tUnp + unp
            End If
        Next i
    End If
    Rpt_Begin T("rptn.fdrmonth"), TF("fdr.rpt.month", MonthKey(asOf)) & "  |  " & Rpt_Period(d1, d2), True
    Rpt_Pairs Array("fdr.rpt.credited", FmtMoney(tCr), "fdr.rpt.paid", FmtMoney(tPd), "fdr.rpt.unpaid", FmtMoney(tUnp))
    If postedNow >= 0 Then Rpt_Text TF("fdr.rpt.runnow", postedNow, maturedNow)
    Rpt_Table Array("rpt.accountno", "rpt.member", "rpt.principal", "rpt.rate", "fdr.rpt.payout", "fdr.rpt.credited", _
                    "fdr.rpt.paid", "fdr.rpt.unpaid", "fdr.rpt.nextcycle", "rpt.maturity", "rpt.status"), _
              Rpt_CollToArray(c, 11), "T,T,M,N,T,M,M,M,D,D,T", "3,6,7,8"
    Rpt_Finish
End Sub
