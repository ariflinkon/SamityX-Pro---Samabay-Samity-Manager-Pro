Attribute VB_Name = "modSavings"
'===============================================================================
' modSavings - members-only savings (Cooperative Societies Act 2001 s.23kha:
' no deposits from non-members; no banking business). There is no way to open
' an account for anyone who is not an active member.
' Products: Compulsory (2101), Voluntary (2102), FDR (2103), DPS (2104).
' Balance = Deposit + Profit + Adjust - Withdraw - Fee (non-void rows).
' Lien-marked amounts (loan security) cannot be withdrawn.
' v1.8.0: collection frequency per account (Daily / Weekly / Monthly, InstAmount), DPS / FDR
' profit (at maturity or monthly for FDR), break before maturity (profit share and fee from
' Settings), approval step for new DPS/FDR/voluntary accounts and for withdrawals.
' v1.10.0 FDR life cycle (cash society): term, payout cycle (at maturity / monthly / quarterly),
' profit credited to the FDR itself at every cycle end (never to another savings account),
' paid out in cash with the Withdraw button (TxnType ProfitPay), Matured status on the
' maturity date, then encashment of principal + unpaid profit (Break / mature) closes it.
'===============================================================================
Option Explicit

Public Function Sav_ProductAccount(ByVal product As String) As String
    Select Case product
        Case "Voluntary": Sav_ProductAccount = Acc_For("SAV_VOLUNTARY")
        Case "FDR": Sav_ProductAccount = Acc_For("SAV_FDR")
        Case "DPS": Sav_ProductAccount = Acc_For("SAV_DPS")
        Case Else: Sav_ProductAccount = Acc_For("SAV_COMPULSORY")
    End Select
End Function

Public Function Sav_Open(ByVal memberID As String, ByVal product As String, ByVal monthlyAmount As Double, _
                         ByVal tenureMonths As Long, ByVal profitRatePct As Double, ByVal openDate As Date, _
                         Optional ByVal frequency As String = "Monthly", Optional ByVal profitMode As String = "") As String
    Dim d As Object, id As String
    If Not Mem_IsActive(memberID) Then Err.Raise vbObjectError + 2401, , T("sav.err.membersonly")
    Select Case product
        Case "Compulsory", "Voluntary", "FDR", "DPS"
        Case Else: Err.Raise vbObjectError + 2402, , T("sav.err.product")
    End Select
    If product = "Compulsory" And LenB(Sav_FindAccount(memberID, "Compulsory")) > 0 Then
        Err.Raise vbObjectError + 2403, , T("sav.err.onecompulsory")
    End If
    If (product = "DPS" Or product = "FDR") And tenureMonths <= 0 Then Err.Raise vbObjectError + 2404, , T("sav.err.tenure")
    If monthlyAmount < 0 Or profitRatePct < 0 Or profitRatePct > 100 Then Err.Raise vbObjectError + 2405, , T("set.err.number")
    Set d = NewDict()
    d("AccountNo") = Seq_Next("DOC.SavingsAccNo")
    d("MemberID") = memberID: d("Product") = product: d("OpenDate") = openDate
    d("MonthlyAmount") = monthlyAmount: d("TenureMonths") = tenureMonths: d("ProfitRatePct") = profitRatePct
    If tenureMonths > 0 Then d("MaturityDate") = DateAdd("m", tenureMonths, openDate)
    d("LienAmount") = 0: d("Status") = "Active"
    Select Case frequency
        Case "Daily", "Weekly", "Monthly"
        Case Else: frequency = "Monthly"
    End Select
    d("Frequency") = frequency: d("InstAmount") = monthlyAmount
    If LenB(profitMode) = 0 Then profitMode = IIf(product = "FDR", "Monthly", "Maturity")
    Select Case profitMode
        Case "Maturity", "Monthly"
        Case "Quarterly": If product <> "FDR" Then Err.Raise vbObjectError + 2414, , T("fdr.err.quarterly")
        Case Else: Err.Raise vbObjectError + 2414, , T("fdr.err.mode")
    End Select
    d("ProfitMode") = profitMode
    d("ApprovalStatus") = "Approved": d("ApprovedBy") = Sec_UserName()
    If product <> "Compulsory" And Setting_Get("ApprovalWorkflow", "0") = "1" Then
        d("Status") = "Pending": d("ApprovalStatus") = "Pending": d("ApprovedBy") = ""
    End If
    id = Data_Add("tblSavingsAcc", d)
    Audit_Log "CREATE", "SavingsAcc", id, NzStr(d("AccountNo")) & " " & product & " " & memberID
    Sav_Open = id
End Function

Public Function Sav_FindAccount(ByVal memberID As String, ByVal product As String) As String
    Dim a As Variant, i As Long
    a = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblSavingsAcc", "Product"))) = product And _
           NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Active" Then
            Sav_FindAccount = NzStr(a(i, 1)): Exit Function
        End If
    Next i
End Function

Public Function Sav_TxnSign(ByVal txnType As String) As Long
    Select Case txnType
        Case "Deposit", "Profit", "Adjust": Sav_TxnSign = 1
        Case "Withdraw", "Fee", "ProfitPay": Sav_TxnSign = -1
    End Select
End Function

Public Function Sav_Balance(ByVal savAccID As String, Optional ByVal asOf As Variant) As Double
    Dim a As Variant, i As Long, cA As Long, cT As Long, cAm As Long, cD As Long, cV As Long
    a = Data_GetAll("tblSavingsTxn")
    If IsEmpty(a) Then Exit Function
    cA = Data_Col("tblSavingsTxn", "SavAccID"): cT = Data_Col("tblSavingsTxn", "TxnType")
    cAm = Data_Col("tblSavingsTxn", "Amount"): cD = Data_Col("tblSavingsTxn", "TxnDate"): cV = Data_Col("tblSavingsTxn", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cA)) = savAccID And NzNum(a(i, cV)) = 0 Then
            If IsMissing(asOf) Then
                Sav_Balance = Sav_Balance + Sav_TxnSign(NzStr(a(i, cT))) * NzNum(a(i, cAm))
            ElseIf NzNum(a(i, cD)) <= CDbl(CDate(asOf)) Then
                Sav_Balance = Sav_Balance + Sav_TxnSign(NzStr(a(i, cT))) * NzNum(a(i, cAm))
            End If
        End If
    Next i
    Sav_Balance = RoundHalfUp(Sav_Balance, 2)
End Function

Public Function Sav_MemberTotal(ByVal memberID As String) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Sav_MemberTotal = Sav_MemberTotal + Sav_Balance(NzStr(a(i, 1)))
    Next i
End Function

Public Function Sav_Available(ByVal savAccID As String) As Double
    Dim r As Object
    Set r = Data_GetRecord("tblSavingsAcc", savAccID)
    If r Is Nothing Then Exit Function
    Sav_Available = Sav_Balance(savAccID) - NzNum(r("LienAmount"))
    If Sav_Available < 0 Then Sav_Available = 0
End Function

' Accounts of a member: 0-based 2D (SavAccID, AccountNo, Product label, Balance, Status, Product code)
Public Function Sav_Accounts(ByVal memberID As String, Optional ByVal activeOnly As Boolean = False) As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant
    a = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 5)
    For i = 1 To UBound(a, 1)
        If Not activeOnly Or NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Active" Then
            r(n, 0) = NzStr(a(i, 1))
            r(n, 1) = NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo")))
            r(n, 5) = NzStr(a(i, Data_Col("tblSavingsAcc", "Product")))
            r(n, 2) = ListLabel("SavingsProduct", r(n, 5))
            r(n, 3) = FmtMoney(Sav_Balance(r(n, 0)), False)
            r(n, 4) = ListLabel("SavStatus", NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))))
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant, j As Long
    ReDim o(0 To n - 1, 0 To 5)
    For i = 0 To n - 1
        For j = 0 To 5: o(i, j) = r(i, j): Next j
    Next i
    Sav_Accounts = o
End Function

' Record a deposit (voucher made by the receipt). Returns SavTxnID.
Public Function Sav_RecordDeposit(ByVal savAccID As String, ByVal amount As Double, ByVal txnDate As Date, _
                                  ByVal receiptID As String, ByVal voucherID As String) As String
    Dim d As Object, acc As Object
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    Set d = NewDict()
    d("TxnDate") = txnDate: d("SavAccID") = savAccID: d("MemberID") = acc("MemberID")
    d("TxnType") = "Deposit": d("Amount") = RoundHalfUp(amount, 2)
    d("ReceiptID") = receiptID: d("VoucherID") = voucherID
    Sav_RecordDeposit = Data_Add("tblSavingsTxn", d)
End Function

' Withdrawal (payment voucher). Compulsory savings: only for a member who is leaving
' (status not Active) unless the user is Admin. Returns VoucherID.
' FDR (v1.10.0): an ordinary withdrawal is the cash payout of the FDR's unpaid accrued profit
' (TxnType ProfitPay, never more than that profit); the principal leaves only with fullPayout
' (encashment at / before maturity, exit settlement), which pays the unpaid profit (ProfitPay)
' and the principal (Withdraw) on one voucher.
Public Function Sav_Withdraw(ByVal savAccID As String, ByVal amount As Double, ByVal txnDate As Date, _
                             ByVal cashAccount As String, ByVal note As String, _
                             Optional ByVal fullPayout As Boolean = False) As String
    Dim acc As Object, lines As Collection, vid As String, d As Object, memberID As String
    Dim isFdr As Boolean, unpaid As Double, profitPart As Double, narr As String
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Err.Raise vbObjectError + 2406, , T("sav.err.noaccount")
    amount = RoundHalfUp(amount, 2)
    If amount <= 0 Then Err.Raise vbObjectError + 2407, , T("sav.err.amount")
    isFdr = (NzStr(acc("Product")) = "FDR")
    If isFdr Then unpaid = Sav_ProfitUnpaid(savAccID)
    If isFdr And Not fullPayout Then
        If unpaid <= 0 Then Err.Raise vbObjectError + 2415, , T("fdr.err.noprofit")
        If amount > unpaid Then Err.Raise vbObjectError + 2408, , TF("fdr.err.profitonly", FmtMoney(unpaid))
    ElseIf amount > Sav_Available(savAccID) Then
        Err.Raise vbObjectError + 2408, , TF("sav.err.available", FmtMoney(Sav_Available(savAccID)))
    End If
    If Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    memberID = NzStr(acc("MemberID"))
    If NzStr(acc("Product")) = "Compulsory" And Mem_IsActive(memberID) And Sec_Role() <> ROLE_ADMIN Then
        Err.Raise vbObjectError + 2409, , T("sav.err.compulsory")
    End If
    If isFdr Then
        profitPart = amount
        If fullPayout Then
            If unpaid < 0 Then unpaid = 0
            If profitPart > unpaid Then profitPart = unpaid
        End If
    End If
    narr = TF("sav.narr.withdraw", NzStr(acc("AccountNo")), Mem_Name(memberID))
    If isFdr And Not fullPayout Then narr = TF("fdr.narr.profitpay", NzStr(acc("AccountNo")), Mem_Name(memberID))
    Set lines = Post_NewLines()
    Post_AddLine lines, Sav_ProductAccount(NzStr(acc("Product"))), amount, 0, memberID, "Savings", savAccID
    Post_AddLine lines, cashAccount, 0, amount
    vid = Post_Voucher(VT_PAYMENT, txnDate, narr, "Savings", savAccID, lines)
    If profitPart > 0 Then
        Set d = NewDict()
        d("TxnDate") = txnDate: d("SavAccID") = savAccID: d("MemberID") = memberID
        d("TxnType") = "ProfitPay": d("Amount") = RoundHalfUp(profitPart, 2): d("VoucherID") = vid: d("Note") = note
        Data_Add "tblSavingsTxn", d
    End If
    If RoundHalfUp(amount - profitPart, 2) > 0 Then
        Set d = NewDict()
        d("TxnDate") = txnDate: d("SavAccID") = savAccID: d("MemberID") = memberID
        d("TxnType") = "Withdraw": d("Amount") = RoundHalfUp(amount - profitPart, 2): d("VoucherID") = vid: d("Note") = note
        Data_Add "tblSavingsTxn", d
    End If
    If isFdr Then Audit_Log "EDIT", "SavingsAcc", savAccID, IIf(fullPayout, "fdr payout ", "fdr profit paid ") & amount
    Sav_Withdraw = vid
End Function

' Most that the Withdraw button may pay from an account: FDR = its unpaid accrued profit,
' other savings = balance less lien.
Public Function Sav_WithdrawLimit(ByVal savAccID As String) As Double
    Dim acc As Object
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    If NzStr(acc("Product")) = "FDR" Then
        Sav_WithdrawLimit = Sav_ProfitUnpaid(savAccID)
    Else
        Sav_WithdrawLimit = Sav_Available(savAccID)
    End If
    If Sav_WithdrawLimit < 0 Then Sav_WithdrawLimit = 0
End Function

' Profit credit (expense 5106 -> savings). Returns VoucherID.
Public Function Sav_PostProfit(ByVal savAccID As String, ByVal amount As Double, ByVal txnDate As Date, _
                               ByVal note As String) As String
    Dim acc As Object, lines As Collection, vid As String, d As Object
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    amount = RoundHalfUp(amount, 2)
    If acc Is Nothing Or amount <= 0 Then Exit Function
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("SAV_PROFIT_EXP"), amount, 0
    Post_AddLine lines, Sav_ProductAccount(NzStr(acc("Product"))), 0, amount, NzStr(acc("MemberID")), "Savings", savAccID
    vid = Post_Voucher(VT_JOURNAL, txnDate, TF("sav.narr.profit", NzStr(acc("AccountNo")), note), "Savings", savAccID, lines)
    Set d = NewDict()
    d("TxnDate") = txnDate: d("SavAccID") = savAccID: d("MemberID") = acc("MemberID")
    d("TxnType") = "Profit": d("Amount") = amount: d("VoucherID") = vid: d("Note") = note
    Data_Add "tblSavingsTxn", d
    Sav_PostProfit = vid
End Function

Public Sub Sav_SetLien(ByVal savAccID As String, ByVal amount As Double, ByVal loanID As String)
    Dim d As Object
    Set d = NewDict()
    d("LienAmount") = RoundHalfUp(amount, 2): d("LienLoanID") = loanID
    Data_Update "tblSavingsAcc", savAccID, d
    Audit_Log "EDIT", "SavingsAcc", savAccID, "lien " & amount & " " & loanID
End Sub

Public Sub Sav_Close(ByVal savAccID As String, ByVal closeDate As Date)
    Dim d As Object
    If Sav_Balance(savAccID) <> 0 Then Err.Raise vbObjectError + 2410, , T("sav.err.closebalance")
    Set d = NewDict()
    d("Status") = "Closed": d("CloseDate") = closeDate
    Data_Update "tblSavingsAcc", savAccID, d
    Audit_Log "EDIT", "SavingsAcc", savAccID, "closed"
End Sub

' Instalments due from the opening date to asOf (inclusive) x instalment, minus deposits.
' Monthly: calendar months (capped at the tenure); Weekly: weeks; Daily: working days (off-days
' and holidays skipped); weekly and daily stop at the maturity date.
Public Function Sav_Arrears(ByVal savAccID As String, ByVal asOf As Date) As Double
    Dim acc As Object, months As Long, due As Double, paid As Double, a As Variant, i As Long, inst As Double
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    inst = Sav_InstAmount(acc)
    If inst <= 0 Or NzStr(acc("Status")) <> "Active" Then Exit Function
    months = Sav_PeriodsDue(acc, asOf)
    If months <= 0 Then Exit Function
    due = months * inst
    a = Data_Select("tblSavingsTxn", "SavAccID", savAccID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType"))) = "Deposit" Then paid = paid + NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
        Next i
    End If
    Sav_Arrears = RoundHalfUp(due - paid, 2)
    If Sav_Arrears < 0 Then Sav_Arrears = 0
End Function

' Instalment of a savings account (InstAmount, else the monthly amount of accounts made before v1.8.0).
Public Function Sav_InstAmount(ByVal acc As Object) As Double
    Sav_InstAmount = NzNum(acc("InstAmount"))
    If Sav_InstAmount <= 0 Then Sav_InstAmount = NzNum(acc("MonthlyAmount"))
End Function

Public Function Sav_Frequency(ByVal acc As Object) As String
    Sav_Frequency = NzStr(acc("Frequency"))
    If LenB(Sav_Frequency) = 0 Then Sav_Frequency = "Monthly"
End Function

' Number of instalments due from the opening date up to asOf (inclusive).
Public Function Sav_PeriodsDue(ByVal acc As Object, ByVal asOf As Date) As Long
    Dim od As Date, lastD As Date, d As Date, n As Long, hol As Object
    od = CDate(acc("OpenDate"))
    If asOf < od Then Exit Function
    Select Case Sav_Frequency(acc)
        Case "Weekly", "Daily"
            lastD = asOf
            If IsDateValue(acc("MaturityDate")) Then
                If CDate(acc("MaturityDate")) - 1 < lastD Then lastD = CDate(acc("MaturityDate")) - 1
            End If
            If Sav_Frequency(acc) = "Weekly" Then
                If lastD >= od Then n = Int((lastD - od) / 7) + 1
            Else
                Set hol = Loan_HolidaySet()
                For d = od To lastD                       ' working days only
                    If Not Loan_IsOffDay(d) And Not hol.Exists(CStr(CLng(d))) Then n = n + 1
                Next d
            End If
        Case Else
            n = (Year(asOf) - Year(od)) * 12 + Month(asOf) - Month(od) + 1
            If NzNum(acc("TenureMonths")) > 0 And n > NzNum(acc("TenureMonths")) Then n = NzNum(acc("TenureMonths"))
    End Select
    If n < 0 Then n = 0
    Sav_PeriodsDue = n
End Function

' Is a savings instalment due on this date (collection sheet)? Monthly: the opening day of the month
' (or the month end when shorter); Weekly: the opening weekday; Daily: every working day.
Public Function Sav_IsDueOn(ByVal acc As Object, ByVal d As Date) As Boolean
    Dim od As Date, dd As Long
    If NzStr(acc("Status")) <> "Active" Or Sav_InstAmount(acc) <= 0 Then Exit Function
    od = CDate(acc("OpenDate"))
    If d < od Then Exit Function
    If IsDateValue(acc("MaturityDate")) Then
        If d >= CDate(acc("MaturityDate")) Then Exit Function
    End If
    Select Case Sav_Frequency(acc)
        Case "Daily": Sav_IsDueOn = Not Loan_IsOffDay(d)
        Case "Weekly": Sav_IsDueOn = (Weekday(d) = Weekday(od))
        Case Else
            dd = Day(od)
            If dd > Day(DateSerial(Year(d), Month(d) + 1, 0)) Then dd = Day(DateSerial(Year(d), Month(d) + 1, 0))
            Sav_IsDueOn = (Day(d) = dd)
    End Select
End Function

'--- Profit: accrued, maturity value, monthly run --------------------------------------------
' Simple profit earned up to asOf: every deposit / withdrawal x rate x days / 365.
Public Function Sav_AccruedProfit(ByVal savAccID As String, ByVal asOf As Date) As Double
    Dim acc As Object, a As Variant, i As Long, sg As Long, rt As Double, d As Double, tt As Double
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    rt = NzNum(acc("ProfitRatePct"))
    If rt <= 0 Then Exit Function
    a = Data_Select("tblSavingsTxn", "SavAccID", savAccID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Select Case NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType")))
            Case "Deposit": sg = 1
            Case "Withdraw": sg = -1
            Case Else: sg = 0
        End Select
        d = NzNum(a(i, Data_Col("tblSavingsTxn", "TxnDate")))
        If sg <> 0 And d <= CDbl(asOf) Then tt = tt + sg * NzNum(a(i, Data_Col("tblSavingsTxn", "Amount"))) * rt / 100# * (CDbl(asOf) - d) / 365#
    Next i
    If tt < 0 Then tt = 0
    Sav_AccruedProfit = RoundHalfUp(tt, 2)
End Function

Public Function Sav_ProfitPosted(ByVal savAccID As String) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblSavingsTxn", "SavAccID", savAccID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType"))) = "Profit" And NzNum(a(i, Data_Col("tblSavingsTxn", "IsVoid"))) = 0 Then
            Sav_ProfitPosted = Sav_ProfitPosted + NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
        End If
    Next i
End Function

' Expected value at maturity. DPS: instalments + profit on the running balance
' (inst x rate/periods-per-year x n(n+1)/2); FDR: principal + simple profit for the tenure.
Public Function Sav_MaturityValue(ByVal savAccID As String) As Double
    Dim acc As Object, n As Double, inst As Double, rt As Double, ppy As Double, p As Double
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    rt = NzNum(acc("ProfitRatePct"))
    Select Case NzStr(acc("Product"))
        Case "DPS"
            inst = Sav_InstAmount(acc)
            ppy = Loan_PeriodsPerYear(Sav_Frequency(acc))
            n = NzNum(acc("TenureMonths")) * ppy / 12#
            Sav_MaturityValue = RoundTaka(inst * n + inst * rt / 100# / ppy * n * (n + 1) / 2#)
        Case "FDR"
            p = Sav_Principal(savAccID)
            Sav_MaturityValue = RoundHalfUp(p + Fdr_TermProfit(p, rt, NzNum(acc("TenureMonths")), NzStr(acc("ProfitMode"))), 2)
        Case Else
            Sav_MaturityValue = Sav_Balance(savAccID)
    End Select
End Function

' Calendar-month profit for the month of monthEnd: balance on the first day x rate / 12, credited once
' per account and month into the account (the member takes it out with a normal withdrawal).
' v2.0.0: compulsory and voluntary savings with a profit rate earn it every month whatever their payout
' setting (they have no maturity, so "at maturity" never paid anything); a DPS only with ProfitMode =
' Monthly (else it gets its profit at maturity, Sav_Break). FDRs follow their own cycles (Fdr_Accrue).
' Returns the number of accounts credited.
Public Function Sav_RunMonthlyProfit(ByVal monthEnd As Date) As Long
    Dim a As Variant, i As Long, id As String, mk As String, b As Double, amt As Double, tx As Variant, isDone As Boolean
    Dim j As Long
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    mk = MonthKey(monthEnd)
    a = Data_GetAll("tblSavingsAcc")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        id = NzStr(a(i, 1))
        If NzNum(a(i, Data_Col("tblSavingsAcc", "IsVoid"))) = 0 And NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Active" _
           And NzStr(a(i, Data_Col("tblSavingsAcc", "Product"))) <> "FDR" _
           And (NzStr(a(i, Data_Col("tblSavingsAcc", "ProfitMode"))) = "Monthly" Or NzStr(a(i, Data_Col("tblSavingsAcc", "Product"))) = "Compulsory" _
                Or NzStr(a(i, Data_Col("tblSavingsAcc", "Product"))) = "Voluntary") _
           And NzNum(a(i, Data_Col("tblSavingsAcc", "ProfitRatePct"))) > 0 Then
            isDone = False
            tx = Data_Select("tblSavingsTxn", "SavAccID", id)
            If Not IsEmpty(tx) Then
                For j = 1 To UBound(tx, 1)
                    If NzStr(tx(j, Data_Col("tblSavingsTxn", "TxnType"))) = "Profit" And NzStr(tx(j, Data_Col("tblSavingsTxn", "Note"))) = mk Then isDone = True
                Next j
            End If
            b = Sav_Balance(id, DateSerial(Year(monthEnd), Month(monthEnd), 1) - 1) - Sav_ProfitPosted(id)
            amt = RoundTaka(b * NzNum(a(i, Data_Col("tblSavingsAcc", "ProfitRatePct"))) / 1200#)
            If Not isDone And amt > 0 Then
                Sav_PostProfit id, amt, monthEnd, mk
                Sav_RunMonthlyProfit = Sav_RunMonthlyProfit + 1
            End If
        End If
    Next i
End Function

'--- Break / mature a DPS or FDR --------------------------------------------------------------
' Preview: Dictionary Balance, Profit, Fee, Payout, Matured, Error.
Public Function Sav_BreakPreview(ByVal savAccID As String, ByVal onDate As Date) As Object
    Dim acc As Object, r As Object, matured As Boolean, pct As Double
    Set r = NewDict()
    r("Balance") = 0#: r("Profit") = 0#: r("Fee") = 0#: r("Payout") = 0#: r("Matured") = False: r("Error") = ""
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then r("Error") = T("sav.err.noaccount"): Set Sav_BreakPreview = r: Exit Function
    If NzStr(acc("Status")) <> "Active" And NzStr(acc("Status")) <> "Matured" Then r("Error") = T("sav.err.closed"): Set Sav_BreakPreview = r: Exit Function
    If NzStr(acc("Product")) = "Compulsory" Then r("Error") = T("sav.err.breakcompulsory"): Set Sav_BreakPreview = r: Exit Function
    If NzNum(acc("LienAmount")) > 0 Then r("Error") = T("sav.err.lien"): Set Sav_BreakPreview = r: Exit Function
    If IsDateValue(acc("MaturityDate")) Then matured = (onDate >= CDate(acc("MaturityDate")))
    If NzStr(acc("Status")) = "Matured" Then matured = True
    If NzStr(acc("Product")) = "Voluntary" Then matured = True       ' general savings: no early-break rule
    pct = IIf(matured, 100#, Val(Setting_Get("SavBreakProfitPct", "0")))
    r("Matured") = matured
    If NzStr(acc("Product")) = "FDR" And matured Then
        ' profit of the whole term (all payout cycles) less what was already credited to the FDR
        r("Profit") = RoundTaka(Fdr_TermProfit(Sav_Principal(savAccID), NzNum(acc("ProfitRatePct")), _
                      NzNum(acc("TenureMonths")), NzStr(acc("ProfitMode"))) - Sav_ProfitPosted(savAccID))
    Else
        r("Profit") = RoundTaka((Sav_AccruedProfit(savAccID, onDate) - Sav_ProfitPosted(savAccID)) * pct / 100#)
    End If
    If r("Profit") < 0 Then r("Profit") = 0
    If NzStr(acc("Product")) = "Voluntary" Then r("Profit") = 0
    r("Balance") = Sav_Balance(savAccID)
    If Not matured Then r("Fee") = Val(Setting_Get("SavBreakFee", "0"))
    If r("Fee") > r("Balance") + r("Profit") Then r("Fee") = r("Balance") + r("Profit")
    r("Payout") = RoundHalfUp(r("Balance") + r("Profit") - r("Fee"), 2)
    Set Sav_BreakPreview = r
End Function

' Breaks (or matures) a DPS / FDR / voluntary account: profit posted (expense), fee taken (income),
' the rest paid out, account closed. Returns the payment VoucherID ("" when nothing to pay).
Public Function Sav_Break(ByVal savAccID As String, ByVal onDate As Date, ByVal cashAccount As String, ByVal note As String) As String
    Dim bp As Object, acc As Object, lines As Collection, vid As String, d As Object, ok As Boolean, isMat As Boolean
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If Not acc Is Nothing Then
        If NzStr(acc("Product")) = "FDR" Then TryAccrueOne savAccID, onDate, ok, isMat   ' cycles that ended up to this date first
    End If
    Set bp = Sav_BreakPreview(savAccID, onDate)
    If LenB(bp("Error")) > 0 Then Err.Raise vbObjectError + 2411, , bp("Error")
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If bp("Profit") > 0 Then Sav_PostProfit savAccID, bp("Profit"), onDate, IIf(bp("Matured"), T("sav.maturity"), T("sav.break"))
    If bp("Fee") > 0 Then
        Set lines = Post_NewLines()
        Post_AddLine lines, Sav_ProductAccount(NzStr(acc("Product"))), bp("Fee"), 0, NzStr(acc("MemberID")), "Savings", savAccID
        Post_AddLine lines, Acc_For("SAV_BREAK_FEE"), 0, bp("Fee"), NzStr(acc("MemberID"))
        vid = Post_Voucher(VT_JOURNAL, onDate, TF("sav.narr.breakfee", NzStr(acc("AccountNo"))), "Savings", savAccID, lines)
        Set d = NewDict()
        d("TxnDate") = onDate: d("SavAccID") = savAccID: d("MemberID") = acc("MemberID")
        d("TxnType") = "Fee": d("Amount") = bp("Fee"): d("VoucherID") = vid: d("Note") = note
        Data_Add "tblSavingsTxn", d
        vid = ""
    End If
    If Sav_Balance(savAccID) > 0 Then vid = Sav_Withdraw(savAccID, Sav_Balance(savAccID), onDate, cashAccount, _
        IIf(bp("Matured"), T("sav.maturity"), T("sav.break")) & " " & note, True)
    Sav_Close savAccID, onDate
    Audit_Log "EDIT", "SavingsAcc", savAccID, IIf(bp("Matured"), "matured", "broken") & " payout " & bp("Payout")
    Sav_Break = vid
End Function

'--- Approval of accounts and withdrawals ------------------------------------------------------
Public Sub Sav_Approve(ByVal savAccID As String, ByVal approve As Boolean)
    Dim acc As Object, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Err.Raise vbObjectError + 2406, , T("sav.err.noaccount")
    If NzStr(acc("ApprovalStatus")) <> "Pending" Then Err.Raise vbObjectError + 2412, , T("appr.err.notpending")
    Set d = NewDict()
    d("ApprovalStatus") = IIf(approve, "Approved", "Rejected"): d("ApprovedBy") = Sec_UserName()
    d("Status") = IIf(approve, "Active", "Closed")
    If Not approve Then d("CloseDate") = Date
    Data_Update "tblSavingsAcc", savAccID, d
    Audit_Log "EDIT", "SavingsAcc", savAccID, IIf(approve, "approved", "rejected")
End Sub

' Withdrawal request (approval step on). Returns ReqID.
Public Function Sav_RequestWithdraw(ByVal savAccID As String, ByVal amount As Double, ByVal reqDate As Date, ByVal note As String) As String
    Dim acc As Object, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Err.Raise vbObjectError + 2406, , T("sav.err.noaccount")
    amount = RoundHalfUp(amount, 2)
    If amount <= 0 Then Err.Raise vbObjectError + 2407, , T("sav.err.amount")
    If amount > Sav_WithdrawLimit(savAccID) Then
        If NzStr(acc("Product")) = "FDR" Then Err.Raise vbObjectError + 2408, , TF("fdr.err.profitonly", FmtMoney(Sav_WithdrawLimit(savAccID)))
        Err.Raise vbObjectError + 2408, , TF("sav.err.available", FmtMoney(Sav_WithdrawLimit(savAccID)))
    End If
    Set d = NewDict()
    d("ReqDate") = reqDate: d("SavAccID") = savAccID: d("MemberID") = acc("MemberID"): d("Amount") = amount
    d("Status") = "Pending": d("Note") = note
    Sav_RequestWithdraw = Data_Add("tblWithdrawReq", d)
    Audit_Log "CREATE", "WithdrawReq", Sav_RequestWithdraw, NzStr(acc("AccountNo")) & " " & amount
End Function

' Approves (pays, balance checked again) or rejects a request. Returns the VoucherID when paid.
Public Function Sav_DecideWithdraw(ByVal reqID As String, ByVal approve As Boolean, ByVal cashAccount As String, _
                                   ByVal payDate As Date) As String
    Dim r As Object, d As Object, vid As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    Set r = Data_GetRecord("tblWithdrawReq", reqID)
    If r Is Nothing Then Err.Raise vbObjectError + 2413, , T("appr.err.notfound")
    If NzStr(r("Status")) <> "Pending" Then Err.Raise vbObjectError + 2412, , T("appr.err.notpending")
    Set d = NewDict()
    d("ApprovedBy") = Sec_UserName()
    If approve Then
        vid = Sav_Withdraw(NzStr(r("SavAccID")), NzNum(r("Amount")), payDate, cashAccount, NzStr(r("Note")))
        d("Status") = "Paid": d("VoucherID") = vid
    Else
        d("Status") = "Rejected"
    End If
    Data_Update "tblWithdrawReq", reqID, d
    Audit_Log "EDIT", "WithdrawReq", reqID, NzStr(d("Status"))
    Sav_DecideWithdraw = vid
End Function

'--- FDR life cycle (v1.10.0) -------------------------------------------------------------------
' Cash society rules: the FDR principal stays in the FDR for its whole term. Its profit is credited
' to the same FDR at the end of every payout cycle and is never moved to another savings account:
'   ProfitMode Monthly = every month, Quarterly = every 3 months, Maturity = one cycle for the term.
'   Cycle k ends k cycles after the opening date (the last one on the maturity date, shorter if the
'   term is not a whole number of cycles). Profit of a cycle = principal x rate / 100 x months / 12
'   (whole taka), e.g. 1,00,000 at 12% monthly = 1,000 a month.
'   Posting: journal Dr 5106 profit expense, Cr 2103 FDR; tblSavingsTxn "Profit", Note "FDR-Cnnn ..."
'   (the cycle number), so a cycle is never credited twice, whoever or whatever runs the job.
'   Cash payout: Withdraw on the FDR = "ProfitPay" (payment voucher Dr 2103, Cr cash), at most the
'   unpaid accrued profit = credited profit - profit paid.
'   Maturity: on / after the maturity date the last cycle is credited and the FDR becomes "Matured"
'   (no more deposits); encashment (Sav_Break) pays principal + unpaid profit and closes it.
' The job runs by itself once a day after login (Fdr_AutoRun) and from the FDR screen.

' Unpaid accrued profit of a savings account: credited profit less profit paid out in cash.
Public Function Sav_ProfitUnpaid(ByVal savAccID As String, Optional ByVal asOf As Variant) As Double
    Dim a As Variant, i As Long, cT As Long, cA As Long, cD As Long, tt As String
    a = Data_Select("tblSavingsTxn", "SavAccID", savAccID)
    If IsEmpty(a) Then Exit Function
    cT = Data_Col("tblSavingsTxn", "TxnType"): cA = Data_Col("tblSavingsTxn", "Amount"): cD = Data_Col("tblSavingsTxn", "TxnDate")
    For i = 1 To UBound(a, 1)
        If IsMissing(asOf) Then
            tt = NzStr(a(i, cT))
        ElseIf NzNum(a(i, cD)) <= CDbl(CDate(asOf)) Then
            tt = NzStr(a(i, cT))
        Else
            tt = ""
        End If
        If tt = "Profit" Then Sav_ProfitUnpaid = Sav_ProfitUnpaid + NzNum(a(i, cA))
        If tt = "ProfitPay" Then Sav_ProfitUnpaid = Sav_ProfitUnpaid - NzNum(a(i, cA))
    Next i
    Sav_ProfitUnpaid = RoundHalfUp(Sav_ProfitUnpaid, 2)
End Function

' Principal of an account: balance less unpaid accrued profit (deposits - withdrawals - fees).
Public Function Sav_Principal(ByVal savAccID As String, Optional ByVal asOf As Variant) As Double
    If IsMissing(asOf) Then
        Sav_Principal = RoundHalfUp(Sav_Balance(savAccID) - Sav_ProfitUnpaid(savAccID), 2)
    Else
        Sav_Principal = RoundHalfUp(Sav_Balance(savAccID, asOf) - Sav_ProfitUnpaid(savAccID, asOf), 2)
    End If
    If Sav_Principal < 0 Then Sav_Principal = 0
End Function

' Months in one payout cycle: Monthly 1, Quarterly 3, at maturity = the whole term.
Public Function Fdr_CycleMonths(ByVal profitMode As String, ByVal tenureMonths As Long) As Long
    Select Case profitMode
        Case "Monthly": Fdr_CycleMonths = 1
        Case "Quarterly": Fdr_CycleMonths = 3
        Case Else: Fdr_CycleMonths = tenureMonths
    End Select
    If Fdr_CycleMonths > tenureMonths Then Fdr_CycleMonths = tenureMonths
    If Fdr_CycleMonths < 0 Then Fdr_CycleMonths = 0
End Function

Public Function Fdr_CycleCount(ByVal tenureMonths As Long, ByVal cycleMonths As Long) As Long
    If tenureMonths <= 0 Or cycleMonths <= 0 Then Exit Function
    Fdr_CycleCount = -Int(-tenureMonths / cycleMonths)
End Function

' Months in cycle k (the last cycle may be shorter).
Public Function Fdr_CycleLen(ByVal k As Long, ByVal cycleMonths As Long, ByVal tenureMonths As Long) As Long
    Fdr_CycleLen = tenureMonths - (k - 1) * cycleMonths
    If Fdr_CycleLen > cycleMonths Then Fdr_CycleLen = cycleMonths
    If Fdr_CycleLen < 0 Then Fdr_CycleLen = 0
End Function

' End date of cycle k (counted from the opening date, so 31 Jan + 1 month = 28/29 Feb, + 2 = 31 Mar).
Public Function Fdr_CycleEnd(ByVal openDate As Date, ByVal k As Long, ByVal cycleMonths As Long, ByVal tenureMonths As Long) As Date
    Dim m As Long
    m = k * cycleMonths
    If m > tenureMonths Then m = tenureMonths
    Fdr_CycleEnd = DateAdd("m", m, openDate)
End Function

Public Function Fdr_CycleProfit(ByVal principal As Double, ByVal ratePct As Double, ByVal months As Long) As Double
    If principal <= 0 Or ratePct <= 0 Or months <= 0 Then Exit Function
    Fdr_CycleProfit = RoundTaka(principal * ratePct / 1200# * months)
End Function

' Profit of one full payout cycle (what the member collects each month / quarter).
Public Function Fdr_PeriodProfit(ByVal principal As Double, ByVal ratePct As Double, ByVal tenureMonths As Long, _
                                 ByVal profitMode As String) As Double
    Fdr_PeriodProfit = Fdr_CycleProfit(principal, ratePct, Fdr_CycleLen(1, Fdr_CycleMonths(profitMode, tenureMonths), tenureMonths))
End Function

' Profit of the whole term = sum of the cycle profits.
Public Function Fdr_TermProfit(ByVal principal As Double, ByVal ratePct As Double, ByVal tenureMonths As Long, _
                               ByVal profitMode As String) As Double
    Dim cm As Long, k As Long
    cm = Fdr_CycleMonths(profitMode, tenureMonths)
    For k = 1 To Fdr_CycleCount(tenureMonths, cm)
        Fdr_TermProfit = Fdr_TermProfit + Fdr_CycleProfit(principal, ratePct, Fdr_CycleLen(k, cm, tenureMonths))
    Next k
End Function

' Cycle numbers already credited (non-void Profit rows with note FDR-Cnnn). FDRs credited by the
' calendar-month run before v1.10.0 (note yyyy-mm) count as their first cycles, in order.
Public Function Fdr_PostedCycles(ByVal savAccID As String) As Object
    Dim a As Variant, i As Long, nt As String, legacy As Long, k As Long, r As Object
    Set r = NewDict()
    a = Data_Select("tblSavingsTxn", "SavAccID", savAccID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType"))) = "Profit" Then
                nt = NzStr(a(i, Data_Col("tblSavingsTxn", "Note")))
                If Left$(nt, 5) = "FDR-C" Then
                    k = CLng(Val(Mid$(nt, 6, 3)))
                    If k > 0 Then r(CStr(k)) = True
                ElseIf nt Like "####-##" Then
                    legacy = legacy + 1
                End If
            End If
        Next i
    End If
    For k = 1 To legacy
        r(CStr(k)) = True
    Next k
    Set Fdr_PostedCycles = r
End Function

' Next cycle end after asOf (Empty when the term is over).
Public Function Fdr_NextCycleDate(ByVal savAccID As String, ByVal asOf As Date) As Variant
    Dim acc As Object, cm As Long, tn As Long, k As Long, od As Date, ce As Date
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    If Not IsDateValue(acc("OpenDate")) Then Exit Function
    tn = CLng(NzNum(acc("TenureMonths"))): cm = Fdr_CycleMonths(NzStr(acc("ProfitMode")), tn): od = CDate(acc("OpenDate"))
    For k = 1 To Fdr_CycleCount(tn, cm)
        ce = Fdr_CycleEnd(od, k, cm, tn)
        If ce > asOf Then Fdr_NextCycleDate = ce: Exit Function
    Next k
End Function

' Credits every cycle of one FDR that ended on or before asOf and is not yet credited, then marks
' the FDR Matured when asOf has reached its maturity date. Returns the number of cycles credited.
Public Function Fdr_AccrueOne(ByVal savAccID As String, ByVal asOf As Date, Optional ByRef matured As Boolean) As Long
    Dim acc As Object, tn As Long, cm As Long, k As Long, n As Long, od As Date, ce As Date, posted As Object
    Dim rt As Double, amt As Double, st As String, d As Object
    matured = False
    Set acc = Data_GetRecord("tblSavingsAcc", savAccID)
    If acc Is Nothing Then Exit Function
    If NzStr(acc("Product")) <> "FDR" Or NzNum(acc("IsVoid")) <> 0 Then Exit Function
    st = NzStr(acc("Status"))
    If st <> "Active" And st <> "Matured" Then Exit Function
    If Not IsDateValue(acc("OpenDate")) Then Exit Function
    tn = CLng(NzNum(acc("TenureMonths"))): rt = NzNum(acc("ProfitRatePct")): od = CDate(acc("OpenDate"))
    ' maturity first, so a cycle that cannot be posted (locked month) never holds the FDR back:
    ' its profit is then added at encashment (Sav_BreakPreview: term profit - profit credited)
    If st = "Active" And IsDateValue(acc("MaturityDate")) Then
        If asOf >= CDate(acc("MaturityDate")) Then
            Set d = NewDict(): d("Status") = "Matured"
            Data_Update "tblSavingsAcc", savAccID, d
            Audit_Log "EDIT", "SavingsAcc", savAccID, "fdr matured " & FmtDate(acc("MaturityDate"))
            matured = True
        End If
    End If
    cm = Fdr_CycleMonths(NzStr(acc("ProfitMode")), tn)
    n = Fdr_CycleCount(tn, cm)
    If rt > 0 And n > 0 Then
        Set posted = Fdr_PostedCycles(savAccID)
        For k = 1 To n
            ce = Fdr_CycleEnd(od, k, cm, tn)
            If ce > asOf Then Exit For
            If Not posted.Exists(CStr(k)) Then
                amt = Fdr_CycleProfit(Sav_Principal(savAccID, ce), rt, Fdr_CycleLen(k, cm, tn))
                If amt > 0 Then
                    Sav_PostProfit savAccID, amt, FdrPostDate(ce), "FDR-C" & Format$(k, "000") & " (" & k & "/" & n & ")"
                    Fdr_AccrueOne = Fdr_AccrueOne + 1
                End If
            End If
        Next k
    End If
End Function

' Voucher date of a cycle's profit: the cycle end, or today when that day can no longer be posted
' (locked month, or older than the user's back-date limit) - the cycle is then credited late, once.
Private Function FdrPostDate(ByVal cycleEnd As Date) As Date
    FdrPostDate = cycleEnd
    If Post_IsLocked(cycleEnd) Or Not Post_BackDateOK(cycleEnd) Then FdrPostDate = Date
End Function

' Runs the FDR job for every FDR up to asOf. One FDR that cannot be posted (e.g. today's month is
' locked) does not stop the others: it is counted in failed and tried again next time.
' Returns the number of cycles credited; matured = FDRs that reached maturity in this run.
Public Function Fdr_Accrue(ByVal asOf As Date, Optional ByRef failed As Long, Optional ByRef matured As Long) As Long
    Dim a As Variant, i As Long, cP As Long, cS As Long, cV As Long, st As String, ok As Boolean, isMat As Boolean, n As Long
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2400, , T("post.err.licence")
    If asOf > Date Then asOf = Date                       ' profit is never credited ahead of time
    failed = 0: matured = 0
    a = Data_GetAll("tblSavingsAcc")
    If IsEmpty(a) Then Exit Function
    cP = Data_Col("tblSavingsAcc", "Product"): cS = Data_Col("tblSavingsAcc", "Status"): cV = Data_Col("tblSavingsAcc", "IsVoid")
    For i = 1 To UBound(a, 1)
        st = NzStr(a(i, cS))
        If NzStr(a(i, cP)) = "FDR" And NzNum(a(i, cV)) = 0 And (st = "Active" Or st = "Matured") Then
            n = TryAccrueOne(NzStr(a(i, 1)), asOf, ok, isMat)
            Fdr_Accrue = Fdr_Accrue + n
            If Not ok Then failed = failed + 1
            If isMat Then matured = matured + 1
        End If
    Next i
End Function

Private Function TryAccrueOne(ByVal savAccID As String, ByVal asOf As Date, ByRef ok As Boolean, ByRef isMat As Boolean) As Long
    ok = False: isMat = False
    On Error GoTo EH
    TryAccrueOne = Fdr_AccrueOne(savAccID, asOf, isMat)
    ok = True
    Exit Function
EH:
    Audit_Log "ERROR", "SavingsAcc", savAccID, "fdr accrual: " & Err.Description
End Function

' Once a day after login / when a screen closes: credit the FDR cycles that have ended and mark
' matured FDRs, for a user who may handle savings while the licence allows writing. Silent.
Public Sub Fdr_AutoRun()
    Static lastRun As Date
    If lastRun = Date Then Exit Sub
    On Error GoTo Skip
    If Not Lic_CanWrite() Then Exit Sub
    If Not Sec_Can("SAVINGS") Then Exit Sub
    If Data_Count("tblSavingsAcc") = 0 Then lastRun = Date: Exit Sub
    lastRun = Date
    Fdr_Accrue Date
    On Error Resume Next                                ' v2.0.0: last month's savings profit, once
    Sav_RunMonthlyProfit DateSerial(Year(Date), Month(Date), 0)
Skip:
End Sub

Public Function Sav_GrandTotal() As Double
    Dim a As Variant, i As Long, cT As Long, cA As Long, cV As Long
    a = Data_GetAll("tblSavingsTxn")
    If IsEmpty(a) Then Exit Function
    cT = Data_Col("tblSavingsTxn", "TxnType"): cA = Data_Col("tblSavingsTxn", "Amount"): cV = Data_Col("tblSavingsTxn", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 Then Sav_GrandTotal = Sav_GrandTotal + Sav_TxnSign(NzStr(a(i, cT))) * NzNum(a(i, cA))
    Next i
End Function
