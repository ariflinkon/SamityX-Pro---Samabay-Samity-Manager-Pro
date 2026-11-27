Attribute VB_Name = "modSamitiDiag"
'===============================================================================
' modSamitiDiag - Samiti data checks for the core diagnostics (App_Diagnostics):
'   vouchers balance, trial balance, sub-ledgers = control accounts (3101, 2101-2104,
'   1201, 1203), orphan rows, duplicate receipt / voucher numbers.
'===============================================================================
Option Explicit

Public Sub App_Diagnostics(ByVal rows As Collection)
    Dim a As Variant, i As Long, d As Object, k As Variant, bad As Long, txt As String, tdr As Currency, tcr As Currency
    Dim cV As Long, cDr As Long, cCr As Long, hdr As Object, x As Currency, y As Currency, p As Variant

    ' each voucher: lines balance and have a header
    Set d = NewDict()
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cV = Data_Col("tblVoucherLines", "VoucherID"): cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
        For i = 1 To UBound(a, 1)
            d(NzStr(a(i, cV))) = CCur(NzNum(d(NzStr(a(i, cV))))) + CCur(NzNum(a(i, cDr))) - CCur(NzNum(a(i, cCr)))
        Next i
    End If
    Set hdr = NewDict()
    a = Data_GetAll("tblVouchers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1): hdr(NzStr(a(i, 1))) = 1: Next i
    End If
    For Each k In d.Keys
        If d(k) <> 0 Then
            bad = bad + 1
            If Len(txt) < 200 Then txt = txt & k & " "
        End If
    Next k
    Diag_AddRow rows, "diag.vouchers", bad = 0, txt
    bad = 0: txt = ""
    For Each k In d.Keys
        If Not hdr.Exists(k) Then
            bad = bad + 1
            If Len(txt) < 200 Then txt = txt & k & " "
        End If
    Next k
    Diag_AddRow rows, "diag.orphanlines", bad = 0, txt

    Post_TrialBalance Date, tdr, tcr
    Diag_AddRow rows, "diag.trial", tdr = tcr, FmtMoney(tdr) & " / " & FmtMoney(tcr)

    ' sub-ledgers vs control accounts (movements only; opening balances excluded)
    x = -Acc_Balance(ACC_SHARE, Date) + Acc_Opening(ACC_SHARE)
    y = CCur(Shr_TotalCapital())
    Diag_AddRow rows, "diag.shares", x = y, FmtMoney(x) & " / " & FmtMoney(y)
    For Each p In Array("Compulsory", "Voluntary", "FDR", "DPS")
        x = -Acc_Balance(Sav_ProductAccount(CStr(p)), Date) + Acc_Opening(Sav_ProductAccount(CStr(p)))
        y = CCur(SavingsByProduct(CStr(p)))
        Diag_AddRow rows, "diag.savings", x = y, ListLabel("SavingsProduct", CStr(p)) & ": " & FmtMoney(x) & " / " & FmtMoney(y)
    Next p
    x = Acc_Balance(ACC_LOAN, Date) - Acc_Opening(ACC_LOAN)
    y = CCur(Loan_TotalOutstanding())
    Diag_AddRow rows, "diag.loans", x = y, FmtMoney(x) & " / " & FmtMoney(y)
    x = Acc_Balance(ACC_BILL_RECV, Date) - Acc_Opening(ACC_BILL_RECV)
    y = CCur(BillsOutstanding())
    Diag_AddRow rows, "diag.bills", x = y, FmtMoney(x) & " / " & FmtMoney(y)

    ' v1.8.0: account roles, partners' capital = sub-ledger, cash + bank reconcile
    txt = Acc_MapProblems()
    Diag_AddRow rows, "diag.accmap", LenB(txt) = 0, txt
    x = -Acc_Balance(Acc_For("PARTNER_CAPITAL"), Date) + Acc_Opening(Acc_For("PARTNER_CAPITAL"))
    y = 0
    p = Partner_List(False)
    If Not IsEmpty(p) Then
        For i = 0 To UBound(p, 1): y = y + CCur(Partner_Totals(CStr(p(i, 0)), Date)("Capital")): Next i
    End If
    Diag_AddRow rows, "diag.partners", x = y, FmtMoney(x) & " / " & FmtMoney(y)
    Set d = Dash_Agg(Date)
    Diag_AddRow rows, "diag.recon", Dash_ReconOK(d), FmtMoney(d("cbBal")) & " / " & FmtMoney(d("cbIn") - d("cbOut"))
    Diag_AddRow rows, "diag.orphanreceipts", Diag_Orphans("tblReceiptLines", "ReceiptID", "tblReceipts") = 0
    Diag_AddRow rows, "diag.orphanschedule", Diag_Orphans("tblLoanSchedule", "LoanID", "tblLoans") = 0
    Diag_AddRow rows, "diag.orphansavings", Diag_Orphans("tblSavingsTxn", "SavAccID", "tblSavingsAcc") = 0
    txt = Diag_Duplicates("tblReceipts", "ReceiptNo")
    Diag_AddRow rows, "diag.dupreceipts", LenB(txt) = 0, txt
    txt = Diag_Duplicates("tblVouchers", "VoucherNo")
    Diag_AddRow rows, "diag.dupvouchers", LenB(txt) = 0, txt
End Sub

Private Function SavingsByProduct(ByVal product As String) As Double
    Dim acc As Variant, i As Long, ids As Object, a As Variant, cA As Long, cT As Long, cAm As Long
    Set ids = NewDict()
    acc = Data_GetAll("tblSavingsAcc")
    If IsEmpty(acc) Then Exit Function
    For i = 1 To UBound(acc, 1)
        If NzStr(acc(i, Data_Col("tblSavingsAcc", "Product"))) = product Then ids(NzStr(acc(i, 1))) = 1
    Next i
    a = Data_GetAll("tblSavingsTxn")
    If IsEmpty(a) Then Exit Function
    cA = Data_Col("tblSavingsTxn", "SavAccID"): cT = Data_Col("tblSavingsTxn", "TxnType"): cAm = Data_Col("tblSavingsTxn", "Amount")
    For i = 1 To UBound(a, 1)
        If ids.Exists(NzStr(a(i, cA))) And NzNum(a(i, Data_Col("tblSavingsTxn", "IsVoid"))) = 0 Then
            SavingsByProduct = SavingsByProduct + Sav_TxnSign(NzStr(a(i, cT))) * NzNum(a(i, cAm))
        End If
    Next i
    SavingsByProduct = RoundHalfUp(SavingsByProduct, 2)
End Function

Private Function BillsOutstanding() As Double
    Dim a As Variant, i As Long
    a = Data_GetAll("tblBills")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblBills", "IsVoid"))) = 0 Then
            BillsOutstanding = BillsOutstanding + NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount")))
        End If
    Next i
    BillsOutstanding = RoundHalfUp(BillsOutstanding, 2)
End Function

