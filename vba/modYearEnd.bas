Attribute VB_Name = "modYearEnd"
'===============================================================================
' modYearEnd - year-end closing and profit distribution (Cooperative Societies
' Act 2001, s.34). Rates come from tblFunds; minimums are enforced:
'   reserve fund >= 15%; bad/doubtful loan fund 10% (only if the society lends);
'   cooperative development fund 3% (posted as payable 2201); other funds <= 10%;
'   remainder = dividend. If losses are carried forward (debit balance on 3301),
'   50% of the remainder offsets them first.
' Dividend by shares held at year end, or month-weighted (average of the 12
' month-end holdings). Posting needs the AGM resolution number and locks the
' year's months. Dividends are paid in cash or credited to savings.
'===============================================================================
Option Explicit

Public Function YE_FYEnd(ByVal fyFrom As Date) As Date
    YE_FYEnd = DateAdd("yyyy", 1, fyFrom) - 1
End Function

' Fund percentages after checking the minimum / maximum of each row.
Public Function YE_FundRates(ByRef msg As String) As Object
    Dim a As Variant, i As Long, d As Object, code As String, pct As Double, mn As Double, mx As Double, lending As Boolean
    Set d = NewDict()
    d("RESERVE") = 0#: d("BADLOAN") = 0#: d("CDF") = 0#: d("OTHER") = 0#
    lending = (Setting_Get("LoanFundEnabled", "1") = "1")
    a = Data_GetAll("tblFunds")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            code = NzStr(a(i, Data_Col("tblFunds", "FundCode")))
            pct = NzNum(a(i, Data_Col("tblFunds", "Percent")))
            mn = NzNum(a(i, Data_Col("tblFunds", "MinPercent")))
            mx = NzNum(a(i, Data_Col("tblFunds", "MaxPercent")))
            If NzNum(a(i, Data_Col("tblFunds", "IsActive"))) <> 0 Then
                If NzNum(a(i, Data_Col("tblFunds", "OnlyIfLending"))) <> 0 And Not lending Then pct = 0: mn = 0
                If pct < mn Then msg = TF("ye.err.min", code, mn): pct = mn
                If mx > 0 And pct > mx Then msg = TF("ye.err.max", code, mx): pct = mx
                d(code) = pct
            End If
        Next i
    End If
    ' statutory floors / ceilings from the fund table (MinPercent / MaxPercent are read-only on screen),
    ' applied even if a percentage was edited badly
    If d("RESERVE") < YE_FundLimit("RESERVE", "MinPercent") Then d("RESERVE") = YE_FundLimit("RESERVE", "MinPercent")
    If d("CDF") < YE_FundLimit("CDF", "MinPercent") Then d("CDF") = YE_FundLimit("CDF", "MinPercent")
    If lending And d("BADLOAN") < YE_FundLimit("BADLOAN", "MinPercent") Then d("BADLOAN") = YE_FundLimit("BADLOAN", "MinPercent")
    If Not lending Then d("BADLOAN") = 0
    If YE_FundLimit("OTHER", "MaxPercent") > 0 And d("OTHER") > YE_FundLimit("OTHER", "MaxPercent") Then d("OTHER") = YE_FundLimit("OTHER", "MaxPercent")
    Set YE_FundRates = d
End Function

' A column of one fund row (tblFunds) by FundCode.
Private Function FundRow(ByVal fundCode As String) As Object
    Dim r As Long
    r = Data_FindRow("tblFunds", "FundCode", fundCode)
    If r > 0 Then Set FundRow = Data_RecordAt("tblFunds", r)
End Function

Public Function YE_FundLimit(ByVal fundCode As String, ByVal col As String) As Double
    Dim f As Object
    Set f = FundRow(fundCode)
    If Not f Is Nothing Then YE_FundLimit = NzNum(f(col))
End Function

' The account a fund is credited to (tblFunds.AccountCode, else the account role).
Public Function YE_FundAccount(ByVal fundCode As String) As String
    Dim f As Object
    Set f = FundRow(fundCode)
    If Not f Is Nothing Then YE_FundAccount = NzStr(f("AccountCode"))
    If LenB(YE_FundAccount) = 0 Then
        Select Case fundCode
            Case "RESERVE": YE_FundAccount = Acc_For("RESERVE_FUND")
            Case "BADLOAN": YE_FundAccount = Acc_For("BADLOAN_FUND")
            Case "CDF": YE_FundAccount = Acc_For("CDF_PAYABLE")
            Case Else: YE_FundAccount = Acc_For("OTHER_FUNDS")
        End Select
    End If
End Function

' Income and expense of the period from voucher lines (closing vouchers of that year excluded).
Private Sub IncomeExpense(ByVal fyFrom As Date, ByVal fyEnd As Date, ByRef incomeTot As Currency, ByRef expenseTot As Currency, _
                          ByRef byAcc As Object)
    Dim a As Variant, i As Long, cA As Long, cD As Long, cDr As Long, cCr As Long, cV As Long, code As String, tx As String
    Dim skip As Object, h As Variant, j As Long
    Set byAcc = NewDict()
    Set skip = NewDict()
    h = Data_Select("tblVouchers", "SourceModule", "YearEnd", True)
    If Not IsEmpty(h) Then
        For j = 1 To UBound(h, 1): skip(NzStr(h(j, 1))) = 1: Next j
    End If
    a = Data_GetAll("tblVoucherLines")
    If IsEmpty(a) Then Exit Sub
    cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
    cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
    cV = Data_Col("tblVoucherLines", "VoucherID")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cD)) >= CDbl(fyFrom) And NzNum(a(i, cD)) <= CDbl(fyEnd) Then
            If Not skip.Exists(NzStr(a(i, cV))) Then
                code = NzStr(a(i, cA))
                tx = Acc_Type(code)
                If tx = "Income" Or tx = "Expense" Then
                    byAcc(code) = CCur(NzNum(byAcc(code))) + CCur(NzNum(a(i, cCr))) - CCur(NzNum(a(i, cDr)))   ' credit-positive
                    If tx = "Income" Then
                        incomeTot = incomeTot + CCur(NzNum(a(i, cCr))) - CCur(NzNum(a(i, cDr)))
                    Else
                        expenseTot = expenseTot + CCur(NzNum(a(i, cDr))) - CCur(NzNum(a(i, cCr)))
                    End If
                End If
            End If
        End If
    Next i
End Sub

' Pure allocation (mirrored in tests/test_reference.py). Returns Dictionary of amounts.
Public Function YE_Allocate(ByVal netProfit As Double, ByVal priorLoss As Double, ByVal rates As Object) As Object
    Dim r As Object, remainder As Double
    Set r = NewDict()
    r("Net") = netProfit: r("PriorLoss") = priorLoss
    r("Reserve") = 0#: r("BadLoan") = 0#: r("CDF") = 0#: r("Other") = 0#: r("LossOffset") = 0#: r("Dividend") = 0#
    If netProfit <= 0 Then Set YE_Allocate = r: Exit Function
    r("Reserve") = RoundHalfUp(netProfit * rates("RESERVE") / 100#, 2)
    r("BadLoan") = RoundHalfUp(netProfit * rates("BADLOAN") / 100#, 2)
    r("CDF") = RoundHalfUp(netProfit * rates("CDF") / 100#, 2)
    r("Other") = RoundHalfUp(netProfit * rates("OTHER") / 100#, 2)
    remainder = RoundHalfUp(netProfit - r("Reserve") - r("BadLoan") - r("CDF") - r("Other"), 2)
    If priorLoss > 0 And remainder > 0 Then
        r("LossOffset") = RoundHalfUp(remainder * 0.5, 2)
        If r("LossOffset") > priorLoss Then r("LossOffset") = priorLoss
        remainder = RoundHalfUp(remainder - r("LossOffset"), 2)
    End If
    r("Dividend") = remainder
    Set YE_Allocate = r
End Function

' Share weight per member: shares at year end, or average of the 12 month-end holdings.
Public Function YE_ShareWeights(ByVal fyFrom As Date, ByVal weighted As Boolean) As Object
    Dim a As Variant, i As Long, d As Object, k As Long, me_ As Date, w As Double, mem As Object, cM As Long, cS As Long
    Set d = NewDict()
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Set YE_ShareWeights = d: Exit Function
    cM = Data_Col("tblMembers", "MemberID"): cS = Data_Col("tblMembers", "Status")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 Then
            If weighted Then
                w = 0
                For k = 1 To 12
                    me_ = DateSerial(Year(fyFrom), Month(fyFrom) + k, 0)
                    w = w + Shr_Qty(NzStr(a(i, cM)), me_)
                Next k
                w = w / 12#
            Else
                w = Shr_Qty(NzStr(a(i, cM)), YE_FYEnd(fyFrom))
            End If
            If w > 0 Then d(NzStr(a(i, cM))) = w
        End If
    Next i
    Set YE_ShareWeights = d
End Function

' Computes (does not post) the year-end figures. Returns a Dictionary for the screen.
Public Function YE_Compute(ByVal anyDateInFY As Date, ByVal weighted As Boolean) As Object
    Dim fs As Date, fe As Date, inc As Currency, exp_ As Currency, byAcc As Object, rates As Object, msg As String
    Dim res As Object, prior As Currency, alloc As Object, k As Variant
    fs = FYStart(anyDateInFY): fe = YE_FYEnd(fs)
    IncomeExpense fs, fe, inc, exp_, byAcc
    Set rates = YE_FundRates(msg)
    prior = -Acc_Balance(Acc_For("UNDISTRIBUTED"), fs - 1)            ' credit-positive balance of undistributed profit
    If prior < 0 Then prior = -prior Else prior = 0   ' debit balance = accumulated loss
    Set alloc = YE_Allocate(CDbl(inc - exp_), CDbl(prior), rates)
    Set res = NewDict()
    res("FY") = FYLabel(fs): res("FYStart") = fs: res("FYEnd") = fe
    res("Income") = CDbl(inc): res("Expense") = CDbl(exp_)
    For Each k In alloc.Keys: res(k) = alloc(k): Next k
    Set res("Rates") = rates
    Set res("ByAcc") = byAcc
    Set res("Weights") = YE_ShareWeights(fs, weighted)
    res("Weighted") = weighted
    res("RateMsg") = msg
    Set YE_Compute = res
End Function

Public Function YE_IsPosted(ByVal fy As String) As Boolean
    Dim a As Variant, i As Long
    a = Data_Select("tblYearEnd", "FY", fy)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblYearEnd", "Status"))) = "Posted" Then YE_IsPosted = True
    Next i
End Function

' Posts closing + appropriation vouchers, creates dividend rows, locks the year. Returns YearEndID.
Public Function YE_Post(ByVal anyDateInFY As Date, ByVal agmResolutionNo As String, ByVal weighted As Boolean) As String
    Dim r As Object, lines As Collection, k As Variant, v As Currency, net As Double, cv As String, av As String
    Dim d As Object, yid As String, w As Object, totW As Double, recs As New Collection, divTot As Double, amt As Double
    Dim m As Date, undist As Double
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3000, , T("post.err.licence")
    If Committee_On() And LenB(Trim$(agmResolutionNo)) = 0 Then Err.Raise vbObjectError + 3001, , T("ye.err.agm")
    Set r = YE_Compute(anyDateInFY, weighted)
    If YE_IsPosted(r("FY")) Then Err.Raise vbObjectError + 3002, , TF("ye.err.posted", r("FY"))
    If r("FYEnd") >= Date Then Err.Raise vbObjectError + 3003, , T("ye.err.notended")
    net = RoundHalfUp(r("Income") - r("Expense"), 2)
    yid = Data_NextID("tblYearEnd")

    ' 1. closing: income/expense accounts to 3901
    Set lines = Post_NewLines()
    For Each k In r("ByAcc").Keys
        v = r("ByAcc")(k)
        If v > 0 Then Post_AddLine lines, CStr(k), CDbl(v), 0
        If v < 0 Then Post_AddLine lines, CStr(k), 0, CDbl(-v)
    Next k
    If net > 0 Then Post_AddLine lines, Acc_For("INCOME_SUMMARY"), 0, net
    If net < 0 Then Post_AddLine lines, Acc_For("INCOME_SUMMARY"), -net, 0
    If lines.Count >= 2 Then cv = Post_Voucher(VT_JOURNAL, r("FYEnd"), TF("ye.narr.close", r("FY")), "YearEnd", yid, lines)

    ' 2. appropriation
    Set w = r("Weights")
    For Each k In w.Keys: totW = totW + w(k): Next k
    Set lines = Post_NewLines()
    If net > 0 Then
        Post_AddLine lines, Acc_For("INCOME_SUMMARY"), net, 0
        If r("Reserve") > 0 Then Post_AddLine lines, YE_FundAccount("RESERVE"), 0, r("Reserve")
        If r("BadLoan") > 0 Then Post_AddLine lines, YE_FundAccount("BADLOAN"), 0, r("BadLoan")
        If r("CDF") > 0 Then Post_AddLine lines, YE_FundAccount("CDF"), 0, r("CDF")
        If r("Other") > 0 Then Post_AddLine lines, YE_FundAccount("OTHER"), 0, r("Other")
        If r("LossOffset") > 0 Then Post_AddLine lines, Acc_For("UNDISTRIBUTED"), 0, r("LossOffset")
        If totW > 0 And r("Dividend") > 0 Then
            For Each k In w.Keys
                amt = RoundHalfUp(r("Dividend") * w(k) / totW, 2)
                If amt > 0 Then
                    divTot = divTot + amt
                    Set d = NewDict()
                    d("YearEndID") = yid: d("FY") = r("FY"): d("MemberID") = CStr(k): d("ShareWeight") = w(k)
                    d("Amount") = amt: d("Status") = "Due"
                    recs.Add d
                    Post_AddLine lines, Acc_For("DIVIDEND_PAYABLE"), 0, amt, CStr(k), "Dividend", yid
                End If
            Next k
        End If
        undist = RoundHalfUp(r("Dividend") - divTot, 2)          ' rounding, or no shareholders
        If undist > 0 Then Post_AddLine lines, Acc_For("UNDISTRIBUTED"), 0, undist
    ElseIf net < 0 Then
        Post_AddLine lines, Acc_For("UNDISTRIBUTED"), -net, 0
        Post_AddLine lines, Acc_For("INCOME_SUMMARY"), 0, -net
    End If
    If lines.Count >= 2 Then av = Post_Voucher(VT_JOURNAL, r("FYEnd"), TF("ye.narr.approp", r("FY"), agmResolutionNo), "YearEnd", yid, lines)
    If recs.Count > 0 Then Data_AddMany "tblDividends", recs

    Set d = NewDict()
    d("YearEndID") = yid: d("FY") = r("FY"): d("FYStart") = r("FYStart"): d("FYEnd") = r("FYEnd")
    d("TotalIncome") = r("Income"): d("TotalExpense") = r("Expense"): d("NetProfit") = net
    d("PriorLoss") = r("PriorLoss"): d("LossOffset") = r("LossOffset"): d("Reserve") = r("Reserve")
    d("BadLoan") = r("BadLoan"): d("CDF") = r("CDF"): d("OtherFunds") = r("Other"): d("Dividend") = divTot
    d("Undistributed") = undist: d("Weighted") = IIf(weighted, 1, 0): d("AGMResolutionNo") = Trim$(agmResolutionNo)
    d("Status") = "Posted": d("ClosingVoucherID") = cv: d("AppropVoucherID") = av: d("PostedDate") = Date
    Data_Add "tblYearEnd", d

    m = r("FYStart")                                        ' lock the 12 months
    Do While m <= r("FYEnd")
        If Not Post_IsLocked(m) Then Post_SetLock MonthKey(m), True
        m = DateAdd("m", 1, m)
    Loop
    Audit_Log "CREATE", "YearEnd", yid, r("FY") & " net " & net & " AGM " & agmResolutionNo
    YE_Post = yid
End Function

' Pays all due dividends of a year: mode "Cash" (Cr cash/bank) or "Savings" (credited to the
' member's voluntary savings, opened if needed; compulsory if the member is inactive).
' mode "Savings": a member who has left (no active savings account) is skipped and stays Due,
' to be paid in cash later; skipped returns how many.
Public Function YE_PayDividends(ByVal yearEndID As String, ByVal mode As String, ByVal payDate As Date, _
                                ByVal cashAccount As String, Optional ByRef skipped As Long) As Long
    Dim a As Variant, i As Long, lines As Collection, vid As String, memberID As String, amt As Double, sid As String
    Dim tot As Double, d As Object, sav As New Collection, sids As New Collection, ids As New Collection
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3000, , T("post.err.licence")
    a = Data_Select("tblDividends", "YearEndID", yearEndID)
    If IsEmpty(a) Then Exit Function
    If mode = "Cash" And Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    Set lines = Post_NewLines()
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblDividends", "Status"))) = "Due" Then
            memberID = NzStr(a(i, Data_Col("tblDividends", "MemberID")))
            amt = NzNum(a(i, Data_Col("tblDividends", "Amount")))
            sid = ""
            If mode = "Savings" Then
                sid = Sav_FindAccount(memberID, "Voluntary")
                If LenB(sid) = 0 And Mem_IsActive(memberID) Then sid = Sav_Open(memberID, "Voluntary", 0, 0, 0, payDate)
            End If
            If mode = "Savings" And LenB(sid) = 0 Then
                skipped = skipped + 1                         ' left the society: pay in cash later
            Else
                Post_AddLine lines, Acc_For("DIVIDEND_PAYABLE"), amt, 0, memberID, "Dividend", yearEndID
                If mode = "Savings" Then
                    Post_AddLine lines, Sav_ProductAccount(NzStr(Data_GetRecord("tblSavingsAcc", sid)("Product"))), 0, amt, memberID, "Savings", sid
                    sids.Add sid: sav.Add amt
                End If
                tot = tot + amt
                ids.Add NzStr(a(i, 1))
            End If
        End If
    Next i
    If ids.Count = 0 Then Exit Function
    If mode = "Cash" Then Post_AddLine lines, cashAccount, 0, tot
    vid = Post_Voucher(IIf(mode = "Cash", VT_PAYMENT, VT_JOURNAL), payDate, T("ye.narr.dividend"), "YearEnd", yearEndID, lines)
    For i = 1 To sids.Count
        Set d = NewDict()
        d("TxnDate") = payDate: d("SavAccID") = sids(i): d("MemberID") = Data_GetRecord("tblSavingsAcc", sids(i))("MemberID")
        d("TxnType") = "Adjust": d("Amount") = sav(i): d("VoucherID") = vid: d("Note") = T("ye.narr.dividend")
        Data_Add "tblSavingsTxn", d
    Next i
    For i = 1 To ids.Count
        Set d = NewDict()
        d("PayMode") = mode: d("PaidDate") = payDate: d("VoucherID") = vid: d("Status") = "Paid"
        Data_Update "tblDividends", ids(i), d
    Next i
    Audit_Log "EDIT", "Dividends", yearEndID, ids.Count & " paid by " & mode
    YE_PayDividends = ids.Count
End Function

Public Function YE_UnpaidDividend(ByVal memberID As String) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblDividends", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblDividends", "Status"))) = "Due" Then YE_UnpaidDividend = YE_UnpaidDividend + NzNum(a(i, Data_Col("tblDividends", "Amount")))
    Next i
End Function

' Pays one member's due dividends in cash (used by exit settlement).
Public Sub YE_PayMemberDividends(ByVal memberID As String, ByVal payDate As Date, ByVal cashAccount As String)
    Dim a As Variant, i As Long, lines As Collection, tot As Double, vid As String, d As Object, ids As New Collection
    a = Data_Select("tblDividends", "MemberID", memberID)
    If IsEmpty(a) Then Exit Sub
    Set lines = Post_NewLines()
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblDividends", "Status"))) = "Due" Then
            Post_AddLine lines, Acc_For("DIVIDEND_PAYABLE"), NzNum(a(i, Data_Col("tblDividends", "Amount"))), 0, memberID, "Dividend", NzStr(a(i, Data_Col("tblDividends", "YearEndID")))
            tot = tot + NzNum(a(i, Data_Col("tblDividends", "Amount")))
            ids.Add NzStr(a(i, 1))
        End If
    Next i
    If ids.Count = 0 Then Exit Sub
    Post_AddLine lines, cashAccount, 0, tot
    vid = Post_Voucher(VT_PAYMENT, payDate, T("ye.narr.dividend"), "YearEnd", memberID, lines)
    For i = 1 To ids.Count
        Set d = NewDict()
        d("PayMode") = "Cash": d("PaidDate") = payDate: d("VoucherID") = vid: d("Status") = "Paid"
        Data_Update "tblDividends", ids(i), d
    Next i
End Sub
