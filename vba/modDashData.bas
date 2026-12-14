Attribute VB_Name = "modDashData"
'===============================================================================
' modDashData (v1.8.0) - every dashboard figure, computed (never typed) from the central
' ledger (tblVoucherLines) and the sub-ledgers, in as few passes as possible.
'   Dash_Agg(asOf)    one pass over the ledger: per account the balance on asOf and the
'                     movements of today / this month / this financial year / all time
'                     (year-end closing vouchers left out, exactly like the I&E report),
'                     cash in / out of the day by source, and the reconciliation check.
'   R_Dashboard(asOf) the full dashboard (sections A-G of the spec) as a printable,
'                     PDF-able report on the report sheet.
' Periods: index 0 today, 1 this month, 2 this financial year, 3 all time.
'===============================================================================
Option Explicit

Public Const DP_TODAY As Long = 0, DP_MONTH As Long = 1, DP_YEAR As Long = 2, DP_ALL As Long = 3

' Account role of a code (reverse of tblAccountMap) for grouping, "" when none.
Private Function RoleOf(ByVal code As String, ByVal roles As Object) As String
    If roles.Exists(code) Then RoleOf = roles(code)
End Function

Private Function RoleMap() As Object
    Dim a As Variant, i As Long, d As Object
    Set d = NewDict()
    a = Data_GetAll("tblAccountMap")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblAccountMap", "IsVoid"))) = 0 Then
                If Not d.Exists(NzStr(a(i, Data_Col("tblAccountMap", "AccountCode")))) Then
                    d(NzStr(a(i, Data_Col("tblAccountMap", "AccountCode")))) = NzStr(a(i, Data_Col("tblAccountMap", "MapKey")))
                End If
            End If
        Next i
    End If
    Set RoleMap = d
End Function

' Source group of the other side of a cash movement (cash-in / cash-out lists of the spec).
Public Function Dash_CashGroup(ByVal code As String, ByVal roles As Object) As String
    Dim r As String
    r = RoleOf(code, roles)
    If Acc_IsCashBank(code) Then Dash_CashGroup = "bank": Exit Function
    Select Case r
        Case "PARTNER_CAPITAL", "PARTNER_DRAWINGS": Dash_CashGroup = "partner"
        Case "SAV_COMPULSORY", "SAV_VOLUNTARY", "SAV_FDR", "SAV_DPS": Dash_CashGroup = "savings"
        Case "LOAN_PRINCIPAL", "LOAN_SC_INCOME", "LOAN_PENALTY": Dash_CashGroup = "loan"
        Case "LOAN_FEE", "ADMISSION_FEE", "FORM_FEE", "PASSBOOK_FEE", "INSURANCE_FUND", "SAV_BREAK_FEE", "BILL_LATE_FEE"
            Dash_CashGroup = "fees"
        Case "SHARE_CAPITAL": Dash_CashGroup = "shares"
        Case "SAV_PROFIT_EXP": Dash_CashGroup = "profitpaid"
        Case Else
            Select Case Acc_Type(code)
                Case "Expense": Dash_CashGroup = "expense"
                Case "Income": Dash_CashGroup = "income"
                Case Else: Dash_CashGroup = "other"
            End Select
    End Select
End Function

' One pass over the ledger. Returns a Dictionary:
'   "acc"   code -> Array(balance asOf, dr/cr per period: d0, c0, d1, c1, d2, c2, d3, c3)
'   "cashIn" / "cashOut"  group -> amount on asOf (cash-in-hand account only)
'   "cashOpen", "cashClose"  cash in hand at the start / end of asOf
'   "cbBal"  cash + bank balance, "cbIn" / "cbOut" all inflows / outflows to cash + bank (with opening)
'   "tbDr" / "tbCr"  trial balance totals (the reconciliation alert)
Public Function Dash_Agg(ByVal asOf As Date) As Object
    Dim res As Object, acc As Object, a As Variant, i As Long, k As String, v As Variant, d As Double, dr As Double, cr As Double
    Dim cA As Long, cD As Long, cDr As Long, cCr As Long, cV As Long, skip As Object, y As Variant, roles As Object
    Dim lim(0 To 3) As Double, p As Long, cashAcc As String, vch As Object, vid As String, ln As Variant
    Dim cashIn As Object, cashOut As Object, tot As Double, other As Double, g As String, cbIn As Double, cbOut As Double
    Dim op As Variant, tbDr As Currency, tbCr As Currency, kv As Variant, j As Long, cashDr As Double, cashCr As Double
    Dim sideTot As Double
    Set res = NewDict(): Set acc = NewDict(): Set skip = NewDict(): Set cashIn = NewDict(): Set cashOut = NewDict()
    Set roles = RoleMap()
    cashAcc = Acc_For("CASH")
    lim(DP_TODAY) = CDbl(asOf): lim(DP_MONTH) = CDbl(DateSerial(Year(asOf), Month(asOf), 1))
    lim(DP_YEAR) = CDbl(FYStart(asOf)): lim(DP_ALL) = 0
    y = Data_GetAll("tblYearEnd")
    If Not IsEmpty(y) Then
        For i = 1 To UBound(y, 1)
            If NzNum(y(i, Data_Col("tblYearEnd", "IsVoid"))) = 0 Then skip(NzStr(y(i, Data_Col("tblYearEnd", "ClosingVoucherID")))) = 1
        Next i
    End If
    ' opening balances
    op = Acc_List("")
    If Not IsEmpty(op) Then
        For i = 0 To UBound(op, 1)
            k = CStr(op(i, 0))
            acc(k) = Array(CDbl(Acc_Opening(k)), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
            If Acc_Opening(k) > 0 Then tbDr = tbDr + Acc_Opening(k) Else tbCr = tbCr - Acc_Opening(k)
            If Acc_IsCashBank(k) Then cbIn = cbIn + Acc_Opening(k)
        Next i
    End If
    Set vch = NewDict()                             ' today's vouchers touching cash: VoucherID -> lines
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit"): cV = Data_Col("tblVoucherLines", "VoucherID")
        For i = 1 To UBound(a, 1)
            d = NzNum(a(i, cD))
            If d <= CDbl(asOf) Then
                k = NzStr(a(i, cA)): dr = NzNum(a(i, cDr)): cr = NzNum(a(i, cCr))
                If acc.Exists(k) Then v = acc(k) Else v = Array(0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
                v(0) = v(0) + dr - cr
                tbDr = tbDr + CCur(dr): tbCr = tbCr + CCur(cr)
                If Not skip.Exists(NzStr(a(i, cV))) Then
                    For p = 0 To 3
                        If (p = DP_TODAY And d = lim(DP_TODAY)) Or (p <> DP_TODAY And d >= lim(p)) Then
                            v(1 + p * 2) = v(1 + p * 2) + dr: v(2 + p * 2) = v(2 + p * 2) + cr
                        End If
                    Next p
                End If
                acc(k) = v
                If Acc_IsCashBank(k) Then cbIn = cbIn + dr: cbOut = cbOut + cr
                If d = CDbl(asOf) Then
                    vid = NzStr(a(i, cV))
                    If vch.Exists(vid) Then ln = vch(vid) Else ln = Array()
                    ReDim Preserve ln(0 To UBound(ln) + 1)
                    ln(UBound(ln)) = Array(k, dr, cr)
                    vch(vid) = ln
                End If
            End If
        Next i
    End If
    ' cash in / out of the day by the source on the other side (proportional within a voucher)
    For Each kv In vch.Keys
        ln = vch(kv)
        cashDr = 0: cashCr = 0: sideTot = 0
        For j = 0 To UBound(ln)
            If ln(j)(0) = cashAcc Then cashDr = cashDr + ln(j)(1): cashCr = cashCr + ln(j)(2)
        Next j
        If cashDr > 0 Then
            For j = 0 To UBound(ln)
                If ln(j)(0) <> cashAcc Then sideTot = sideTot + ln(j)(2)
            Next j
            For j = 0 To UBound(ln)
                If ln(j)(0) <> cashAcc And ln(j)(2) > 0 And sideTot > 0 Then
                    g = Dash_CashGroup(CStr(ln(j)(0)), roles)
                    cashIn(g) = NzNum(cashIn(g)) + cashDr * ln(j)(2) / sideTot
                End If
            Next j
        End If
        sideTot = 0
        If cashCr > 0 Then
            For j = 0 To UBound(ln)
                If ln(j)(0) <> cashAcc Then sideTot = sideTot + ln(j)(1)
            Next j
            For j = 0 To UBound(ln)
                If ln(j)(0) <> cashAcc And ln(j)(1) > 0 And sideTot > 0 Then
                    g = Dash_CashGroup(CStr(ln(j)(0)), roles)
                    cashOut(g) = NzNum(cashOut(g)) + cashCr * ln(j)(1) / sideTot
                End If
            Next j
        End If
    Next kv
    Set res("acc") = acc: Set res("cashIn") = cashIn: Set res("cashOut") = cashOut: Set res("roles") = roles
    If acc.Exists(cashAcc) Then
        res("cashClose") = RoundHalfUp(acc(cashAcc)(0), 2)
        res("cashOpen") = RoundHalfUp(acc(cashAcc)(0) - acc(cashAcc)(1) + acc(cashAcc)(2), 2)
    Else
        res("cashClose") = 0#: res("cashOpen") = 0#
    End If
    res("cbIn") = RoundHalfUp(cbIn, 2): res("cbOut") = RoundHalfUp(cbOut, 2)
    tot = 0
    For Each kv In acc.Keys
        If Acc_IsCashBank(CStr(kv)) Then tot = tot + acc(kv)(0)
    Next kv
    res("cbBal") = RoundHalfUp(tot, 2)
    res("tbDr") = tbDr: res("tbCr") = tbCr
    Set Dash_Agg = res
End Function

' Credit-positive movement of one account for a period (income style), 0 when no movement.
Public Function Dash_Cr(ByVal agg As Object, ByVal code As String, ByVal period As Long) As Double
    If LenB(code) = 0 Then Exit Function
    If agg("acc").Exists(code) Then Dash_Cr = RoundHalfUp(agg("acc")(code)(2 + period * 2) - agg("acc")(code)(1 + period * 2), 2)
End Function

' Debit-positive movement (expense style).
Public Function Dash_Dr(ByVal agg As Object, ByVal code As String, ByVal period As Long) As Double
    Dash_Dr = -Dash_Cr(agg, code, period)
End Function

Public Function Dash_Bal(ByVal agg As Object, ByVal code As String) As Double
    If LenB(code) = 0 Then Exit Function
    If agg("acc").Exists(code) Then Dash_Bal = RoundHalfUp(agg("acc")(code)(0), 2)
End Function

' Sum of all accounts of a type (Income credit-positive, Expense debit-positive) for a period.
Public Function Dash_TypeTotal(ByVal agg As Object, ByVal accType As String, ByVal period As Long) As Double
    Dim k As Variant
    For Each k In agg("acc").Keys
        If Acc_Type(CStr(k)) = accType Then
            If accType = "Income" Then
                Dash_TypeTotal = Dash_TypeTotal + Dash_Cr(agg, CStr(k), period)
            Else
                Dash_TypeTotal = Dash_TypeTotal + Dash_Dr(agg, CStr(k), period)
            End If
        End If
    Next k
    Dash_TypeTotal = RoundHalfUp(Dash_TypeTotal, 2)
End Function

' Net profit = all income - all expense (profit paid to customers is an expense) for a period.
Public Function Dash_NetProfit(ByVal agg As Object, ByVal period As Long) As Double
    Dash_NetProfit = RoundHalfUp(Dash_TypeTotal(agg, "Income", period) - Dash_TypeTotal(agg, "Expense", period), 2)
End Function

' Reconciliation: cash + bank = all inflows - all outflows, and the trial balance balances.
Public Function Dash_ReconOK(ByVal agg As Object) As Boolean
    Dash_ReconOK = (Abs(agg("cbBal") - (agg("cbIn") - agg("cbOut"))) < 0.01) And (agg("tbDr") = agg("tbCr"))
End Function

' Loans disbursed (cash loans; reschedules left out) in a period.
Public Function Dash_Disbursed(ByVal asOf As Date, ByVal period As Long, Optional ByRef cnt As Long) As Double
    Dim a As Variant, i As Long, d As Double, lo As Double
    cnt = 0
    Select Case period
        Case DP_TODAY: lo = CDbl(asOf)
        Case DP_MONTH: lo = CDbl(DateSerial(Year(asOf), Month(asOf), 1))
        Case DP_YEAR: lo = CDbl(FYStart(asOf))
        Case Else: lo = 0
    End Select
    a = Data_GetAll("tblLoans")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        d = NzNum(a(i, Data_Col("tblLoans", "DisburseDate")))
        If d > 0 And d >= lo And d <= CDbl(asOf) And NzNum(a(i, Data_Col("tblLoans", "IsVoid"))) = 0 _
           And LenB(NzStr(a(i, Data_Col("tblLoans", "ParentLoanID")))) = 0 Then
            Dash_Disbursed = Dash_Disbursed + NzNum(a(i, Data_Col("tblLoans", "DisbursedAmount")))
            cnt = cnt + 1
        End If
    Next i
End Function

' Bad loans: count, outstanding principal and the three groups 1..L1, L1+1..L2, over L2 days.
Public Function Dash_BadLoans(ByVal asOf As Date, ByRef cnt As Long, ByRef grp() As Double) As Double
    Dim a As Variant, i As Long, days As Long, outP As Double
    ReDim grp(1 To 3)
    cnt = 0
    a = Data_Select("tblLoans", "Status", "Active")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If Loan_IsBad(NzStr(a(i, 1)), asOf, days, outP) Then
            cnt = cnt + 1
            Dash_BadLoans = Dash_BadLoans + outP
            If days <= Loan_AgeLimit(1) Then
                grp(1) = grp(1) + outP
            ElseIf days <= Loan_AgeLimit(2) Then
                grp(2) = grp(2) + outP
            Else
                grp(3) = grp(3) + outP
            End If
        End If
    Next i
End Function

' Savings by product: Dictionary product -> Array(active count, balance, deposits, withdrawals) (all time to asOf).
Public Function Dash_Savings(ByVal asOf As Date) As Object
    Dim res As Object, a As Variant, i As Long, prod As Object, p As String, id As String, v As Variant, sg As Long, tt As String
    Set res = NewDict(): Set prod = NewDict()
    For Each v In Array("Compulsory", "Voluntary", "DPS", "FDR"): res(CStr(v)) = Array(0#, 0#, 0#, 0#): Next v
    a = Data_GetAll("tblSavingsAcc")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            id = NzStr(a(i, 1)): p = NzStr(a(i, Data_Col("tblSavingsAcc", "Product")))
            prod(id) = p
            If (NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Active" Or NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Matured") _
               And NzNum(a(i, Data_Col("tblSavingsAcc", "IsVoid"))) = 0 Then
                If res.Exists(p) Then v = res(p): v(0) = v(0) + 1: res(p) = v
            End If
        Next i
    End If
    a = Data_GetAll("tblSavingsTxn")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblSavingsTxn", "IsVoid"))) = 0 And NzNum(a(i, Data_Col("tblSavingsTxn", "TxnDate"))) <= CDbl(asOf) Then
                p = NzStr(prod(NzStr(a(i, Data_Col("tblSavingsTxn", "SavAccID")))))
                If res.Exists(p) Then
                    v = res(p): tt = NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType")))
                    sg = Sav_TxnSign(tt)
                    v(1) = v(1) + sg * NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
                    If tt = "Deposit" Then v(2) = v(2) + NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
                    If tt = "Withdraw" Or tt = "ProfitPay" Then v(3) = v(3) + NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
                    res(p) = v
                End If
            End If
        Next i
    End If
    ' DPS / FDR totals count active accounts only: a broken or closed account has a zero balance
    Set Dash_Savings = res
End Function

' Receipt-line totals by type between two dates (collection mix, instalment split).
Public Function Dash_LineMix(ByVal d1 As Date, ByVal d2 As Date) As Object
    Dim res As Object, a As Variant, i As Long, rd As Object, dates As Object, rid As String, cR As Long, cT As Long
    Dim cA As Long, cV As Long, h As Variant
    Set res = NewDict(): Set dates = NewDict()
    h = Data_GetAll("tblReceipts")
    If Not IsEmpty(h) Then
        For i = 1 To UBound(h, 1)
            If NzNum(h(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then dates(NzStr(h(i, 1))) = NzNum(h(i, Data_Col("tblReceipts", "ReceiptDate")))
        Next i
    End If
    a = Data_GetAll("tblReceiptLines")
    If IsEmpty(a) Then Set Dash_LineMix = res: Exit Function
    cR = Data_Col("tblReceiptLines", "ReceiptID"): cT = Data_Col("tblReceiptLines", "LineType")
    cA = Data_Col("tblReceiptLines", "Amount"): cV = Data_Col("tblReceiptLines", "IsVoid")
    For i = 1 To UBound(a, 1)
        rid = NzStr(a(i, cR))
        If NzNum(a(i, cV)) = 0 And dates.Exists(rid) Then
            If dates(rid) >= CDbl(d1) And dates(rid) <= CDbl(d2) Then res(NzStr(a(i, cT))) = NzNum(res(NzStr(a(i, cT)))) + NzNum(a(i, cA))
        End If
    Next i
    Set Dash_LineMix = res
End Function

' Receipts total per day (collection) between two dates: Dictionary CLng(date) -> amount.
' v2.0.0 growth charts: for the 12 month-ends up to asOf (the current month ends on asOf), the savings
' balance (all products), loans outstanding (principal accounts) and members on the books.
' sav / loans / mem are filled 1 To 12.
Public Sub Dash_Growth(ByVal asOf As Date, ByRef sav() As Double, ByRef loans() As Double, ByRef mem() As Double)
    Dim ends(1 To 12) As Double, i As Long, j As Long, a As Variant, d As Double, amt As Double, roles As Object
    Dim code As String, op As Variant, st As String, sd As Double, ad As Double, m As Date
    ReDim sav(1 To 12): ReDim loans(1 To 12): ReDim mem(1 To 12)
    For i = 1 To 12
        m = DateSerial(Year(asOf), Month(asOf) - 12 + i, 1)
        ends(i) = CDbl(DateSerial(Year(m), Month(m) + 1, 0))
        If ends(i) > CDbl(asOf) Then ends(i) = CDbl(asOf)
    Next i
    a = Data_GetAll("tblSavingsTxn")
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            If NzNum(a(j, Data_Col("tblSavingsTxn", "IsVoid"))) = 0 Then
                d = NzNum(a(j, Data_Col("tblSavingsTxn", "TxnDate")))
                amt = Sav_TxnSign(NzStr(a(j, Data_Col("tblSavingsTxn", "TxnType")))) * NzNum(a(j, Data_Col("tblSavingsTxn", "Amount")))
                For i = 1 To 12
                    If d <= ends(i) Then sav(i) = sav(i) + amt
                Next i
            End If
        Next j
    End If
    Set roles = RoleMap()
    op = Acc_List("")
    If Not IsEmpty(op) Then
        For j = 0 To UBound(op, 1)
            If RoleOf(CStr(op(j, 0)), roles) = "LOAN_PRINCIPAL" Then
                For i = 1 To 12
                    loans(i) = loans(i) + Acc_Opening(CStr(op(j, 0)))
                Next i
            End If
        Next j
    End If
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            code = NzStr(a(j, Data_Col("tblVoucherLines", "AccountCode")))
            If RoleOf(code, roles) = "LOAN_PRINCIPAL" Then
                d = NzNum(a(j, Data_Col("tblVoucherLines", "VoucherDate")))
                amt = NzNum(a(j, Data_Col("tblVoucherLines", "Debit"))) - NzNum(a(j, Data_Col("tblVoucherLines", "Credit")))
                For i = 1 To 12
                    If d <= ends(i) Then loans(i) = loans(i) + amt
                Next i
            End If
        Next j
    End If
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            st = NzStr(a(j, Data_Col("tblMembers", "Status")))
            ad = NzNum(a(j, Data_Col("tblMembers", "AdmissionDate")))
            sd = NzNum(a(j, Data_Col("tblMembers", "StatusDate")))
            If st <> "Pending" And ad > 0 Then
                For i = 1 To 12
                    If ad <= ends(i) And (st = "Active" Or sd = 0 Or sd > ends(i)) Then mem(i) = mem(i) + 1
                Next i
            End If
        Next j
    End If
End Sub

Public Function Dash_DailyCollection(ByVal d1 As Date, ByVal d2 As Date) As Object
    Dim res As Object, a As Variant, i As Long, d As Double
    Set res = NewDict()
    a = Data_GetAll("tblReceipts")
    If IsEmpty(a) Then Set Dash_DailyCollection = res: Exit Function
    For i = 1 To UBound(a, 1)
        d = NzNum(a(i, Data_Col("tblReceipts", "ReceiptDate")))
        If NzNum(a(i, Data_Col("tblReceipts", "IsVoid"))) = 0 And d >= CDbl(d1) And d <= CDbl(d2) Then
            res(CStr(CLng(Int(d)))) = NzNum(res(CStr(CLng(Int(d))))) + NzNum(a(i, Data_Col("tblReceipts", "TotalAmount")))
        End If
    Next i
    Set Dash_DailyCollection = res
End Function

Public Function Dash_DailyDisbursed(ByVal d1 As Date, ByVal d2 As Date) As Object
    Dim res As Object, a As Variant, i As Long, d As Double
    Set res = NewDict()
    a = Data_GetAll("tblLoans")
    If IsEmpty(a) Then Set Dash_DailyDisbursed = res: Exit Function
    For i = 1 To UBound(a, 1)
        d = NzNum(a(i, Data_Col("tblLoans", "DisburseDate")))
        If d >= CDbl(d1) And d <= CDbl(d2) And NzNum(a(i, Data_Col("tblLoans", "IsVoid"))) = 0 _
           And LenB(NzStr(a(i, Data_Col("tblLoans", "ParentLoanID")))) = 0 Then
            res(CStr(CLng(Int(d)))) = NzNum(res(CStr(CLng(Int(d))))) + NzNum(a(i, Data_Col("tblLoans", "DisbursedAmount")))
        End If
    Next i
    Set Dash_DailyDisbursed = res
End Function

' Top officers this month by collection: 1-based (name, collected, target, achievement %).
Public Function Dash_TopOfficers(ByVal asOf As Date) As Variant
    Dim st As Object, k As Variant, n As Long, r() As Variant, i As Long, j As Long, tmp As Variant, top As Long, c As Long
    Set st = Fld_OfficerStats(DateSerial(Year(asOf), Month(asOf), 1), asOf)
    If st.Count = 0 Then Exit Function
    ReDim r(1 To st.Count, 1 To 4)
    For Each k In st.Keys
        n = n + 1
        r(n, 1) = st(k)(0): r(n, 2) = st(k)(5): r(n, 3) = st(k)(4): r(n, 4) = st(k)(6)
    Next k
    For i = 2 To n                                     ' highest collection first
        For j = i To 2 Step -1
            If r(j, 2) <= r(j - 1, 2) Then Exit For
            For c = 1 To 4: tmp = r(j, c): r(j, c) = r(j - 1, c): r(j - 1, c) = tmp: Next c
        Next j
    Next i
    top = CLng(Val(Setting_Get("DashTopOfficers", "5")))
    If top < 1 Then top = 5
    If n > top Then n = top
    Dim o() As Variant
    ReDim o(1 To n, 1 To 4)
    For i = 1 To n
        For c = 1 To 4: o(i, c) = r(i, c): Next c
    Next i
    Dash_TopOfficers = o
End Function

'=== Full dashboard (printable) ======================================================
Private Function P4(ByVal agg As Object, ByVal code As String, ByVal crPositive As Boolean) As Variant
    Dim p As Long, r(0 To 3) As Variant
    For p = 0 To 3
        If crPositive Then r(p) = Dash_Cr(agg, code, p) Else r(p) = Dash_Dr(agg, code, p)
    Next p
    P4 = r
End Function

Private Sub AddP4(ByVal c As Collection, ByVal label As String, ByVal v As Variant)
    c.Add Array(label, v(0), v(1), v(2), v(3))
End Sub

Public Sub R_Dashboard(ByVal asOf As Date)
    Dim agg As Object, c As Collection, v As Variant, k As Variant, sv As Object, cnt As Long, grp() As Double, bad As Double
    Dim r As Variant, i As Long, mix As Object, dc As Object, dd As Object, d As Date, x As Double, roles As Object
    Dim inc(0 To 3) As Variant, p As Long, fees(0 To 3) As Double, cbx As Variant
    Set agg = Dash_Agg(asOf)
    Set roles = agg("roles")
    Rpt_Begin T("rptn.dashboard"), TF("rpt.asof", FmtDate(asOf)), True
    If Not Dash_ReconOK(agg) Then Rpt_Text T("dash.recon.bad") & "  " & FmtMoney(agg("cbBal")) & " / " & _
        FmtMoney(agg("cbIn") - agg("cbOut")), True
    ' A. Partners
    If Partner_IsEnabled() Then
        r = Partner_Summary(asOf)
        Rpt_Table Array("rpt.partner", "rpt.invested", "rpt.capitalout", "rpt.capital", "rpt.profitout"), r, "T,M,M,M,M", "2,3,4,5", T("dash.sec.partners")
    End If
    ' B. Bank and cash
    Set c = New Collection
    cbx = Acc_List("CASHBANK")
    If Not IsEmpty(cbx) Then
        For i = 0 To UBound(cbx, 1)
            If CStr(cbx(i, 0)) <> Acc_For("CASH") And agg("acc").Exists(CStr(cbx(i, 0))) Then
                v = agg("acc")(CStr(cbx(i, 0)))
                c.Add Array(CStr(cbx(i, 1)), RoundHalfUp(v(7), 2), RoundHalfUp(v(8), 2), RoundHalfUp(v(0), 2))
            End If
        Next i
    End If
    Rpt_Table Array("rpt.bankaccount", "rpt.deposits", "rpt.withdrawals", "rpt.balance"), Rpt_CollToArray(c, 4), "T,M,M,M", "2,3,4", T("dash.sec.bank")
    Set c = New Collection
    c.Add Array(T("dash.cash.open"), agg("cashOpen"))
    For Each k In Array("bank", "partner", "savings", "loan", "fees", "shares", "income", "other")
        If NzNum(agg("cashIn")(k)) <> 0 Then c.Add Array(T("dash.in." & k), RoundHalfUp(agg("cashIn")(k), 2))
    Next k
    For Each k In Array("loan", "expense", "profitpaid", "partner", "bank", "savings", "shares", "other", "income", "fees")
        If NzNum(agg("cashOut")(k)) <> 0 Then c.Add Array(T("dash.out." & k), -RoundHalfUp(agg("cashOut")(k), 2))
    Next k
    c.Add Array(T("dash.cash.close"), agg("cashClose"))
    Rpt_Table Array("rpt.particulars", "rpt.amount"), Rpt_CollToArray(c, 2), "T,M", "", T("dash.sec.cash")
    ' C. Savings and deposits
    Set sv = Dash_Savings(asOf)
    Set c = New Collection
    For Each k In Array("Compulsory", "Voluntary", "DPS", "FDR")
        v = sv(k)
        c.Add Array(ListLabel("SavingsProduct", CStr(k)), v(0), v(2), v(3), v(1))
    Next k
    c.Add Array(T("dash.loandps"), "", Loan_SavingsCollected(), "", "")
    Rpt_Table Array("rpt.product", "rpt.activecount", "rpt.deposits", "rpt.withdrawals", "rpt.balance"), Rpt_CollToArray(c, 5), "T,T,M,M,M", "", T("dash.sec.savings")
    ' D. Loans
    Set c = New Collection
    c.Add Array(T("dash.disb.today"), Dash_Disbursed(asOf, DP_TODAY, cnt), cnt)
    c.Add Array(T("dash.disb.month"), Dash_Disbursed(asOf, DP_MONTH, cnt), cnt)
    c.Add Array(T("dash.disb.all"), Dash_Disbursed(asOf, DP_ALL, cnt), cnt)
    c.Add Array(T("dash.outstanding"), Loan_TotalOutstanding(), "")
    bad = Dash_BadLoans(asOf, cnt, grp)
    c.Add Array(T("dash.bad"), bad, cnt)
    c.Add Array(TF("rpt.bucketrange", 1, Loan_AgeLimit(1)), grp(1), "")
    c.Add Array(TF("rpt.bucketrange", Loan_AgeLimit(1) + 1, Loan_AgeLimit(2)), grp(2), "")
    c.Add Array(TF("rpt.bucketover", Loan_AgeLimit(2)), grp(3), "")
    Rpt_Table Array("rpt.particulars", "rpt.amount", "rpt.count"), Rpt_CollToArray(c, 3), "T,M,T", "", T("dash.sec.loans")
    Set mix = Dash_LineMix(DateSerial(Year(asOf), Month(asOf), 1), asOf)
    Rpt_Pairs Array(T("rcpt.lt.LoanPrincipal"), NzNum(mix("LoanPrincipal")), T("rcpt.lt.LoanSC"), NzNum(mix("LoanSC")), _
                    T("rcpt.lt.LoanSavings"), NzNum(mix("LoanSavings")), T("rcpt.lt.Penalty"), NzNum(mix("Penalty"))), T("dash.split"), "M"
    ' E. Income, F. Fund, G. Expenses and profit (today / month / year / all time)
    Set c = New Collection
    AddP4 c, T("dash.inc.interest"), P4(agg, Acc_For("LOAN_SC_INCOME"), True)
    AddP4 c, T("dash.inc.penalty"), P4(agg, Acc_For("LOAN_PENALTY"), True)
    AddP4 c, T("dash.inc.procfee"), P4(agg, Acc_For("LOAN_FEE"), True)
    AddP4 c, T("dash.inc.admission"), P4(agg, Acc_For("ADMISSION_FEE"), True)
    AddP4 c, T("dash.inc.form"), P4(agg, Acc_For("FORM_FEE"), True)
    AddP4 c, T("dash.inc.passbook"), P4(agg, Acc_For("PASSBOOK_FEE"), True)
    For p = 0 To 3
        inc(p) = Dash_TypeTotal(agg, "Income", p)
        x = 0
        For Each k In Array("LOAN_SC_INCOME", "LOAN_PENALTY", "LOAN_FEE", "ADMISSION_FEE", "FORM_FEE", "PASSBOOK_FEE")
            x = x + Dash_Cr(agg, Acc_For(CStr(k)), p)
        Next k
        fees(p) = RoundHalfUp(inc(p) - x, 2)
    Next p
    c.Add Array(T("dash.inc.other"), fees(0), fees(1), fees(2), fees(3))
    c.Add Array(T("dash.inc.total"), inc(0), inc(1), inc(2), inc(3))
    Rpt_Table Array("rpt.particulars", "rpt.today", "rpt.thismonth", "rpt.thisyear", "rpt.alltime"), Rpt_CollToArray(c, 5), "T,M,M,M,M", "", T("dash.sec.income")
    Set c = New Collection
    c.Add Array(T("dash.fund.balance"), Fund_Balance(asOf))
    c.Add Array(T("dash.fund.collected"), Fund_Collected(FYStart(asOf), asOf))
    c.Add Array(T("dash.fund.adjusted"), FundAdjustedTotal())
    Rpt_Table Array("rpt.particulars", "rpt.amount"), Rpt_CollToArray(c, 2), "T,M", "", T("dash.sec.fund")
    Set c = New Collection
    For Each k In agg("acc").Keys
        If Acc_Type(CStr(k)) = "Expense" Then
            v = P4(agg, CStr(k), False)
            ' every active expense head is listed (salary, rent, electricity, entertainment, ...), even at zero;
            ' an inactive head only while it still has postings
            If Acc_IsActive(CStr(k)) Or v(3) <> 0 Then AddP4 c, Acc_Name(CStr(k)), v
        End If
    Next k
    c.Add Array(T("dash.exp.total"), Dash_TypeTotal(agg, "Expense", 0), Dash_TypeTotal(agg, "Expense", 1), _
                Dash_TypeTotal(agg, "Expense", 2), Dash_TypeTotal(agg, "Expense", 3))
    c.Add Array(T("dash.netprofit"), Dash_NetProfit(agg, 0), Dash_NetProfit(agg, 1), Dash_NetProfit(agg, 2), Dash_NetProfit(agg, 3))
    Rpt_Table Array("rpt.particulars", "rpt.today", "rpt.thismonth", "rpt.thisyear", "rpt.alltime"), Rpt_CollToArray(c, 5), "T,M,M,M,M", "", T("dash.sec.expense")
    ' Extras: 7 days, collection mix, approvals, officers
    Set dc = Dash_DailyCollection(asOf - 6, asOf): Set dd = Dash_DailyDisbursed(asOf - 6, asOf)
    Set c = New Collection
    For d = asOf - 6 To asOf
        c.Add Array(CDbl(d), NzNum(dc(CStr(CLng(d)))), NzNum(dd(CStr(CLng(d)))))
    Next d
    Rpt_Table Array("rpt.date", "rpt.collection", "rpt.disbursed"), Rpt_CollToArray(c, 3), "D,M,M", "2,3", T("dash.sec.trend")
    Set c = New Collection
    For Each k In mix.Keys
        c.Add Array(T("rcpt.lt." & k), mix(k))
    Next k
    Rpt_Table Array("rpt.particulars", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c, 2), 1), "T,M", "2", T("dash.sec.mix")
    Rpt_Pairs Array(T("dash.pending"), CStr(Wf_PendingCount()))
    r = Dash_TopOfficers(asOf)
    Rpt_Table Array("rpt.officer", "rpt.collection", "rpt.target", "rpt.achievement"), r, "T,M,M,N", "", T("dash.sec.officers")
    Rpt_Finish False
End Sub

Private Function FundAdjustedTotal() As Double
    Dim a As Variant, i As Long
    a = Data_GetAll("tblFundAdjust")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblFundAdjust", "IsVoid"))) = 0 Then FundAdjustedTotal = FundAdjustedTotal + NzNum(a(i, Data_Col("tblFundAdjust", "Principal")))
    Next i
End Function
