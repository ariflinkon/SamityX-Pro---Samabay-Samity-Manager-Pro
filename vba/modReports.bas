Attribute VB_Name = "modReports"
'===============================================================================
' modReports (Samiti) - all society reports, rendered by the kit's modRpt.
' Reports read data only: they never call Lic_RequireWrite.
'===============================================================================
Option Explicit

Private mLastReceipt As String                 ' receipt on rptReceipt (App_ShareInfo)

'=== Helpers ======================================================================
' Account movements between two dates (inclusive): code -> Array(debit, credit)
' Year-end closing vouchers are left out: they move income/expense to 3901 and would show a closed
' year's income and expenditure as zero.
Private Function Movements(ByVal fromDate As Date, ByVal toDate As Date) As Object
    Dim a As Variant, i As Long, d As Object, cA As Long, cD As Long, cDr As Long, cCr As Long, k As String, v As Variant
    Dim skip As Object, y As Variant, cV As Long
    Set d = NewDict()
    Set skip = NewDict()
    y = Data_GetAll("tblYearEnd")
    If Not IsEmpty(y) Then
        For i = 1 To UBound(y, 1)
            If NzNum(y(i, Data_Col("tblYearEnd", "IsVoid"))) = 0 Then skip(NzStr(y(i, Data_Col("tblYearEnd", "ClosingVoucherID")))) = 1
        Next i
    End If
    a = Data_GetAll("tblVoucherLines")
    If IsEmpty(a) Then Set Movements = d: Exit Function
    cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
    cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit"): cV = Data_Col("tblVoucherLines", "VoucherID")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cD)) >= CDbl(fromDate) And NzNum(a(i, cD)) <= CDbl(toDate) And Not skip.Exists(NzStr(a(i, cV))) Then
            k = NzStr(a(i, cA))
            If d.Exists(k) Then v = d(k) Else v = Array(0#, 0#)
            v(0) = v(0) + NzNum(a(i, cDr)): v(1) = v(1) + NzNum(a(i, cCr))
            d(k) = v
        End If
    Next i
    Set Movements = d
End Function

'=== Accounting reports =============================================================
' Cash book / bank book / any account ledger with running balance.
Public Sub R_Ledger(ByVal accCode As String, ByVal d1 As Date, ByVal d2 As Date, Optional ByVal titleKey As String = "rptn.ledger")
    Dim a As Variant, vh As Object, i As Long, c As New Collection, bal As Currency, op As Currency
    Dim cA As Long, cD As Long, cDr As Long, cCr As Long, cV As Long, cN As Long, h As Variant, r As Variant
    op = Acc_Balance(accCode, d1 - 1)
    Set vh = NewDict()
    h = Data_GetAll("tblVouchers")
    If Not IsEmpty(h) Then
        For i = 1 To UBound(h, 1)
            vh(NzStr(h(i, 1))) = Array(NzStr(h(i, Data_Col("tblVouchers", "VoucherNo"))), NzStr(h(i, Data_Col("tblVouchers", "Narration"))))
        Next i
    End If
    a = Data_GetAll("tblVoucherLines")
    bal = op
    c.Add Array(d1, T("rpt.opening"), "", Empty, Empty, CDbl(op))
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
        cV = Data_Col("tblVoucherLines", "VoucherID"): cN = Data_Col("tblVoucherLines", "LineNarration")
        Dim hit As New Collection, sel As Variant, j As Long
        For i = 1 To UBound(a, 1)                         ' filter first, then sort only this account's lines
            If NzStr(a(i, cA)) = accCode And NzNum(a(i, cD)) >= CDbl(d1) And NzNum(a(i, cD)) <= CDbl(d2) Then
                hit.Add Array(NzNum(a(i, cD)) + i / 10000000#, i)
            End If
        Next i
        If hit.Count > 0 Then
            ReDim sel(1 To hit.Count, 1 To 2)
            For j = 1 To hit.Count: sel(j, 1) = hit(j)(0): sel(j, 2) = hit(j)(1): Next j
            sel = Rpt_Sort(sel, 1)
            For j = 1 To UBound(sel, 1)
                i = sel(j, 2)
                bal = bal + CCur(NzNum(a(i, cDr))) - CCur(NzNum(a(i, cCr)))
                r = Array("", "")
                If vh.Exists(NzStr(a(i, cV))) Then r = vh(NzStr(a(i, cV)))
                c.Add Array(a(i, cD), Trim$(r(1) & " " & NzStr(a(i, cN))), r(0), _
                    IIf(NzNum(a(i, cDr)) > 0, a(i, cDr), Empty), IIf(NzNum(a(i, cCr)) > 0, a(i, cCr), Empty), CDbl(bal))
            Next j
        End If
    End If
    Rpt_Begin T(titleKey) & " - " & accCode & " " & Acc_Name(accCode), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.date", "rpt.particulars", "rpt.voucher", "rpt.debit", "rpt.credit", "rpt.balance"), _
              Rpt_CollToArray(c, 6), "D,T,T,M,M,M", "4,5"
    Rpt_Finish
End Sub

Public Sub R_CashBook(ByVal d1 As Date, ByVal d2 As Date)
    R_Ledger Acc_For("CASH"), d1, d2, "rptn.cashbook"
End Sub

Public Sub R_BankBook(ByVal accCode As String, ByVal d1 As Date, ByVal d2 As Date)
    If LenB(accCode) = 0 Then accCode = Acc_For("BANK")
    R_Ledger accCode, d1, d2, "rptn.bankbook"
End Sub

Public Sub R_TrialBalance(ByVal asOf As Date)
    Dim r As Variant, tdr As Currency, tcr As Currency, i As Long, o As Variant
    r = Post_TrialBalance(asOf, tdr, tcr)
    If Not IsEmpty(r) Then
        ReDim o(1 To UBound(r, 1), 1 To 4)
        For i = 1 To UBound(r, 1)
            o(i, 1) = r(i, 1): o(i, 2) = r(i, 2): o(i, 3) = r(i, 4): o(i, 4) = r(i, 5)
        Next i
    End If
    Rpt_Begin T("rptn.trialbal"), TF("rpt.asof", FmtDate(asOf))
    Rpt_Table Array("rpt.code", "rpt.account", "rpt.debit", "rpt.credit"), o, "T,T,M,M", "3,4"
    If tdr <> tcr Then Rpt_Text T("rpt.tbmismatch"), True
    Rpt_Finish
End Sub

' Income and expenditure (also used as profit and loss account).
Public Sub R_IncomeExpenditure(ByVal d1 As Date, ByVal d2 As Date, Optional ByVal titleKey As String = "rptn.ie")
    Dim mv As Object, k As Variant, inc As New Collection, ex As New Collection, ti As Double, te As Double, v As Double
    Set mv = Movements(d1, d2)
    For Each k In mv.Keys
        Select Case Acc_Type(CStr(k))
            Case "Income"
                v = mv(k)(1) - mv(k)(0)
                If v <> 0 Then inc.Add Array(CStr(k), Acc_Name(CStr(k)), v): ti = ti + v
            Case "Expense"
                v = mv(k)(0) - mv(k)(1)
                If v <> 0 Then ex.Add Array(CStr(k), Acc_Name(CStr(k)), v): te = te + v
        End Select
    Next k
    Rpt_Begin T(titleKey), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.code", "rpt.income", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(inc, 3), 1), "T,T,M", "3", T("rpt.income")
    Rpt_Table Array("rpt.code", "rpt.expense", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(ex, 3), 1), "T,T,M", "3", T("rpt.expense")
    Rpt_Pairs Array("rpt.totalincome", FmtMoney(ti), "rpt.totalexpense", FmtMoney(te), _
                    IIf(ti >= te, "rpt.surplus", "rpt.deficit"), FmtMoney(Abs(ti - te)))
    Rpt_Finish
End Sub

Public Sub R_BalanceSheet(ByVal asOf As Date)
    Dim r As Variant, tdr As Currency, tcr As Currency, i As Long, assets As New Collection, liab As New Collection
    Dim ta As Double, tlv As Double, surplus As Double, v As Double
    r = Post_TrialBalance(asOf, tdr, tcr)
    If Not IsEmpty(r) Then
        For i = 1 To UBound(r, 1)
            v = NzNum(r(i, 4)) - NzNum(r(i, 5))
            Select Case r(i, 3)
                Case "Asset": assets.Add Array(r(i, 1), r(i, 2), v): ta = ta + v
                Case "Liability", "Equity": liab.Add Array(r(i, 1), r(i, 2), -v): tlv = tlv - v
                Case "Income": surplus = surplus - v
                Case "Expense": surplus = surplus - v
            End Select
        Next i
    End If
    If surplus <> 0 Then liab.Add Array("", T("rpt.currentsurplus"), surplus): tlv = tlv + surplus
    Rpt_Begin T("rptn.bs"), TF("rpt.asof", FmtDate(asOf))
    Rpt_Table Array("rpt.code", "rpt.liabilities", "rpt.amount"), Rpt_CollToArray(liab, 3), "T,T,M", "3", T("rpt.liabilities")
    Rpt_Table Array("rpt.code", "rpt.assets", "rpt.amount"), Rpt_CollToArray(assets, 3), "T,T,M", "3", T("rpt.assets")
    If Abs(ta - tlv) > 0.005 Then Rpt_Text T("rpt.tbmismatch"), True
    Rpt_Finish
End Sub

Public Sub R_DailyStatement(ByVal d As Date)
    Dim mv As Object, k As Variant, rc As New Collection, py As New Collection, opening As Currency, closing As Currency
    Dim cb As Variant, a As Variant
    a = Acc_List("CASHBANK")
    If Not IsEmpty(a) Then
        For cb = 0 To UBound(a, 1)
            opening = opening + Acc_Balance(CStr(a(cb, 0)), d - 1)
            closing = closing + Acc_Balance(CStr(a(cb, 0)), d)
        Next cb
    End If
    Set mv = Movements(d, d)
    For Each k In mv.Keys
        If Not Acc_IsCashBank(CStr(k)) Then
            If mv(k)(1) > 0 Then rc.Add Array(CStr(k), Acc_Name(CStr(k)), mv(k)(1))
            If mv(k)(0) > 0 Then py.Add Array(CStr(k), Acc_Name(CStr(k)), mv(k)(0))
        End If
    Next k
    Rpt_Begin T("rptn.daily"), FmtDate(d)
    Rpt_Pairs Array("rpt.openingcashbank", CDbl(opening)), , "M"
    Rpt_Table Array("rpt.code", "rpt.receipts", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(rc, 3), 1), "T,T,M", "3", T("rpt.receipts")
    Rpt_Table Array("rpt.code", "rpt.payments", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(py, 3), 1), "T,T,M", "3", T("rpt.payments")
    Rpt_Pairs Array("rpt.closingcashbank", CDbl(closing)), , "M"
    Rpt_Finish
End Sub

Public Sub R_ExpenseSummary(ByVal d1 As Date, ByVal d2 As Date)
    Dim mv As Object, k As Variant, c As New Collection
    Set mv = Movements(d1, d2)
    For Each k In mv.Keys
        If Acc_Type(CStr(k)) = "Expense" Then c.Add Array(CStr(k), Acc_Name(CStr(k)), mv(k)(0) - mv(k)(1))
    Next k
    Rpt_Begin T("rptn.expense"), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.code", "rpt.expense", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c, 3), 1), "T,T,M", "3"
    Rpt_Finish
End Sub

Public Sub R_Voucher(ByVal voucherID As String)
    Dim h As Object, a As Variant, i As Long, c As New Collection
    Set h = Data_GetRecord("tblVouchers", voucherID)
    If h Is Nothing Then Exit Sub
    a = Data_Select("tblVoucherLines", "VoucherID", voucherID, True)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            c.Add Array(NzStr(a(i, Data_Col("tblVoucherLines", "AccountCode"))), Acc_Name(NzStr(a(i, Data_Col("tblVoucherLines", "AccountCode")))), _
                Mem_Name(NzStr(a(i, Data_Col("tblVoucherLines", "MemberID")))), _
                IIf(NzNum(a(i, Data_Col("tblVoucherLines", "Debit"))) > 0, a(i, Data_Col("tblVoucherLines", "Debit")), Empty), _
                IIf(NzNum(a(i, Data_Col("tblVoucherLines", "Credit"))) > 0, a(i, Data_Col("tblVoucherLines", "Credit")), Empty))
        Next i
    End If
    Rpt_Begin T("rptn.voucher") & " " & NzStr(h("VoucherNo")), FmtDate(h("VoucherDate")) & "  |  " & NzStr(h("VoucherType")) & _
        IIf(NzNum(h("IsVoid")) <> 0, "  |  " & T("rpt.void"), "")
    Rpt_Table Array("rpt.code", "rpt.account", "rpt.member", "rpt.debit", "rpt.credit"), Rpt_CollToArray(c, 5), "T,T,T,M,M", "4,5"
    Rpt_Text T("rpt.narration") & ": " & NzStr(h("Narration"))
    Rpt_Text T("rpt.inwords") & ": " & AmountInWords(h("TotalDebit"))
    Rpt_Finish
End Sub

'=== Member, share, savings reports ==================================================
Public Sub R_MemberList(ByVal status As String)
    Dim a As Variant, i As Long, c As New Collection
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 And (LenB(status) = 0 Or NzStr(a(i, Data_Col("tblMembers", "Status"))) = status) Then
                c.Add Array(NzStr(a(i, Data_Col("tblMembers", "MemberNo"))), NzStr(a(i, Data_Col("tblMembers", "NameBn"))), _
                    NzStr(a(i, Data_Col("tblMembers", "FatherOrHusband"))), NzStr(a(i, Data_Col("tblMembers", "Mobile"))), _
                    a(i, Data_Col("tblMembers", "AdmissionDate")), ListLabel("MemberStatus", NzStr(a(i, Data_Col("tblMembers", "Status")))), _
                    Shr_Qty(NzStr(a(i, 1))), Mem_AreaName(NzStr(a(i, Data_Col("tblMembers", "AreaID")))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.members"), IIf(LenB(status) > 0, ListLabel("MemberStatus", status), T("rpt.all"))
    Rpt_Table Array("rpt.memberno", "rpt.name", "mem.FatherOrHusband", "mem.Mobile", "mem.AdmissionDate", "rpt.status", "rpt.shares", _
                    "mem.AreaID"), Rpt_CollToArray(c, 8), "T,T,T,T,D,T,I,T", "7"
    Rpt_Finish
End Sub

' Member statement / passbook: shares, every savings account, loans and receipts.
Public Sub R_MemberStatement(ByVal memberID As String, ByVal d1 As Date, ByVal d2 As Date)
    Dim m As Object, acc As Variant, a As Variant, i As Long, j As Long, c As Collection, bal As Double, sid As String
    Dim lo As Variant, tx As String
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.statement"), NzStr(m("MemberNo")) & " - " & NzStr(m("NameBn")) & "  |  " & Rpt_Period(d1, d2)
    Rpt_Pairs Array("rpt.shares", Shr_Qty(memberID) & " x " & FmtMoney(Shr_FaceValue()) & " = " & FmtMoney(Shr_Amount(memberID)), _
                    "rpt.savingstotal", FmtMoney(Sav_MemberTotal(memberID)), _
                    "rpt.loanout", FmtMoney(Loan_MemberOutstanding(memberID)), _
                    "rpt.billdues", FmtMoney(Bill_MemberDues(memberID)), _
                    "rpt.dividenddue", FmtMoney(YE_UnpaidDividend(memberID)))
    acc = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If Not IsEmpty(acc) Then
        For j = 1 To UBound(acc, 1)
            sid = NzStr(acc(j, 1))
            Set c = New Collection
            bal = Sav_Balance(sid, d1 - 1)
            c.Add Array(d1, T("rpt.opening"), Empty, Empty, bal)
            a = Data_Select("tblSavingsTxn", "SavAccID", sid)
            If Not IsEmpty(a) Then
                a = Rpt_Sort(a, Data_Col("tblSavingsTxn", "TxnDate"))
                For i = 1 To UBound(a, 1)
                    If NzNum(a(i, Data_Col("tblSavingsTxn", "TxnDate"))) >= CDbl(d1) And NzNum(a(i, Data_Col("tblSavingsTxn", "TxnDate"))) <= CDbl(d2) Then
                        tx = NzStr(a(i, Data_Col("tblSavingsTxn", "TxnType")))
                        bal = bal + Sav_TxnSign(tx) * NzNum(a(i, Data_Col("tblSavingsTxn", "Amount")))
                        c.Add Array(a(i, Data_Col("tblSavingsTxn", "TxnDate")), T("rpt.tt." & tx), _
                            IIf(Sav_TxnSign(tx) > 0, a(i, Data_Col("tblSavingsTxn", "Amount")), Empty), _
                            IIf(Sav_TxnSign(tx) < 0, a(i, Data_Col("tblSavingsTxn", "Amount")), Empty), RoundHalfUp(bal, 2))
                    End If
                Next i
            End If
            Rpt_Table Array("rpt.date", "rpt.particulars", "rpt.deposit", "rpt.withdraw", "rpt.balance"), Rpt_CollToArray(c, 5), "D,T,M,M,M", "3,4", _
                ListLabel("SavingsProduct", NzStr(acc(j, Data_Col("tblSavingsAcc", "Product")))) & " - " & NzStr(acc(j, Data_Col("tblSavingsAcc", "AccountNo")))
        Next j
    End If
    lo = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(lo) Then
        Set c = New Collection
        For i = 1 To UBound(lo, 1)
            c.Add Array(NzStr(lo(i, Data_Col("tblLoans", "LoanNo"))), lo(i, Data_Col("tblLoans", "DisburseDate")), _
                NzNum(lo(i, Data_Col("tblLoans", "DisbursedAmount"))), Loan_OutstandingPrincipal(NzStr(lo(i, 1))), _
                ListLabel("LoanStatus", NzStr(lo(i, Data_Col("tblLoans", "Status")))))
        Next i
        Rpt_Table Array("rpt.loanno", "rpt.disbursed", "rpt.amount", "rpt.outstanding", "rpt.status"), Rpt_CollToArray(c, 5), "T,D,M,M,T", , T("rpt.loans")
    End If
    Rpt_Finish False
End Sub


Public Sub R_ShareRegister()
    Dim a As Variant, i As Long, c As New Collection, q As Long
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            q = Shr_Qty(NzStr(a(i, 1)))
            If q <> 0 Then c.Add Array(NzStr(a(i, Data_Col("tblMembers", "MemberNo"))), NzStr(a(i, Data_Col("tblMembers", "NameBn"))), q, Shr_Amount(NzStr(a(i, 1))))
        Next i
    End If
    Rpt_Begin T("rptn.shareregister"), TF("rpt.asof", FmtDate(Date)) & "  |  " & T("rpt.facevalue") & " " & FmtMoney(Shr_FaceValue())
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.shares", "rpt.amount"), Rpt_CollToArray(c, 4), "T,T,I,M", "3,4"
    Rpt_Finish
End Sub

Public Sub R_ShareCertificate(ByVal shareTxnID As String)
    Dim tx As Object, m As Object
    Set tx = Data_GetRecord("tblShareTxn", shareTxnID)
    If tx Is Nothing Then Exit Sub
    Set m = Mem_Get(NzStr(tx("MemberID")))
    If m Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.sharecert"), T("rpt.certno") & " " & NzStr(tx("CertificateNo"))
    Rpt_Text TF("rpt.certtext", NzStr(m("NameBn")), NzStr(m("FatherOrHusband")), NzStr(m("MemberNo")), _
                FmtNum(tx("Qty")), FmtMoney(tx("Rate")), FmtMoney(tx("Amount")), AmountInWords(tx("Amount")), FmtDate(tx("TxnDate"))), False, 6
    Rpt_Sheet().Range("A1:F20").BorderAround xlDouble, xlThick, , RGB(31, 74, 107)
    Rpt_Finish
End Sub

Public Sub R_SavingsRegister()
    Dim a As Variant, i As Long, c As New Collection
    a = Data_GetAll("tblSavingsAcc")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblSavingsAcc", "IsVoid"))) = 0 Then
                c.Add Array(NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), Mem_No(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), _
                    Mem_Name(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), ListLabel("SavingsProduct", NzStr(a(i, Data_Col("tblSavingsAcc", "Product")))), _
                    a(i, Data_Col("tblSavingsAcc", "OpenDate")), Sav_Balance(NzStr(a(i, 1))), NzNum(a(i, Data_Col("tblSavingsAcc", "LienAmount"))), _
                    ListLabel("SavStatus", NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.savingsregister"), TF("rpt.asof", FmtDate(Date)), True
    Rpt_Table Array("rpt.accno", "rpt.memberno", "rpt.name", "rpt.product", "rpt.opened", "rpt.balance", "rpt.lien", "rpt.status"), _
              Rpt_CollToArray(c, 8), "T,T,T,T,D,M,M,T", "6,7"
    Rpt_Finish
End Sub

Public Sub R_SavingsArrears(ByVal asOf As Date)
    Dim a As Variant, i As Long, c As New Collection, arr As Double
    a = Data_Select("tblSavingsAcc", "Product", "Compulsory")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            arr = Sav_Arrears(NzStr(a(i, 1)), asOf)
            If arr > 0 Then c.Add Array(Mem_No(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), Mem_Name(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), _
                NzNum(a(i, Data_Col("tblSavingsAcc", "MonthlyAmount"))), arr)
        Next i
    End If
    Rpt_Begin T("rptn.savingsarrears"), TF("rpt.asof", FmtDate(asOf))
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.monthly", "rpt.arrears"), Rpt_CollToArray(c, 4), "T,T,M,M", "4"
    Rpt_Finish
End Sub

Public Sub R_MaturityList(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, md As Double, st As String
    a = Data_GetAll("tblSavingsAcc")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            md = NzNum(a(i, Data_Col("tblSavingsAcc", "MaturityDate")))
            st = NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))      ' v1.10.0: matured, not yet encashed, too
            If md >= CDbl(d1) And md <= CDbl(d2) And (st = "Active" Or st = "Matured") And NzNum(a(i, Data_Col("tblSavingsAcc", "IsVoid"))) = 0 Then
                c.Add Array(NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), Mem_Name(NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))), _
                    ListLabel("SavingsProduct", NzStr(a(i, Data_Col("tblSavingsAcc", "Product")))), md, Sav_Balance(NzStr(a(i, 1))), _
                    ListLabel("SavStatus", st))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.maturity"), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.accno", "rpt.name", "rpt.product", "rpt.maturity", "rpt.balance", "rpt.status"), Rpt_CollToArray(c, 6), "T,T,T,D,M,T", "5"
    Rpt_Finish
End Sub

Public Function Mem_No(ByVal memberID As String) As String
    Dim r As Object
    Set r = Data_GetRecord("tblMembers", memberID)
    If Not r Is Nothing Then Mem_No = NzStr(r("MemberNo"))
End Function

Public Sub R_IDCard(ByVal memberID As String)
    Dim m As Object, p As String, shp As Shape
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.idcard"), ""
    Rpt_Pairs Array("rpt.memberno", NzStr(m("MemberNo")), "rpt.name", NzStr(m("NameBn")), "mem.FatherOrHusband", NzStr(m("FatherOrHusband")), _
                    "mem.Mobile", NzStr(m("Mobile")), "mem.AdmissionDate", FmtDate(m("AdmissionDate")), "mem.PresentAddress", NzStr(m("PresentAddress")))
    Rpt_Sheet().Range("A3:D12").BorderAround xlContinuous, xlMedium, , RGB(31, 74, 107)
    p = NzStr(m("PhotoPath"))
    If FileExists(p) Then
        On Error Resume Next
        Set shp = Rpt_Sheet().Shapes.AddPicture(p, msoFalse, msoTrue, Rpt_Sheet().Range("D5").Left, Rpt_Sheet().Range("D5").Top, 70, 85)
        On Error GoTo 0
    End If
    Rpt_Finish False
End Sub

Public Sub R_AdmissionForm(ByVal memberID As String)
    Dim m As Object, k As Variant, pairs() As Variant, i As Long
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Sub
    ReDim pairs(0 To 41)
    For Each k In Array("MemberNo", "NameBn", "NameEn", "FatherOrHusband", "MotherName", "NID", "DOB", "Mobile", "PresentAddress", _
                        "PermanentAddress", "Occupation", "BusinessName", "AdmissionDate", "AdmissionResolutionNo", "NomineeName", _
                        "NomineeRelation", "NomineeNID", "NomineeSharePct", "Status", "StatusDate", "UnitID")
        pairs(i) = "mem." & k
        Select Case k
            Case "DOB", "AdmissionDate", "StatusDate": pairs(i + 1) = FmtDate(m(k))
            Case "Status": pairs(i + 1) = ListLabel("MemberStatus", NzStr(m(k)))
            Case Else: pairs(i + 1) = NzStr(m(k))
        End Select
        i = i + 2
    Next k
    Rpt_Begin T("rptn.admission"), ""
    Rpt_Pairs pairs
    Rpt_Text T("rpt.declaration"), False, 3
    Rpt_Finish
End Sub

'=== Loan reports ===================================================================
Public Sub R_LoanRegister(ByVal status As String)
    Dim a As Variant, i As Long, c As New Collection, od As Double, days As Long
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If LenB(status) = 0 Or NzStr(a(i, Data_Col("tblLoans", "Status"))) = status Then
                days = Loan_DaysOverdue(NzStr(a(i, 1)), Date, od)
                c.Add Array(NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), Mem_No(NzStr(a(i, Data_Col("tblLoans", "MemberID")))), _
                    Mem_Name(NzStr(a(i, Data_Col("tblLoans", "MemberID")))), a(i, Data_Col("tblLoans", "DisburseDate")), _
                    NzNum(a(i, Data_Col("tblLoans", "DisbursedAmount"))), Loan_OutstandingPrincipal(NzStr(a(i, 1))), od, days, _
                    ListLabel("LoanStatus", NzStr(a(i, Data_Col("tblLoans", "Status")))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.loanregister"), IIf(LenB(status) > 0, ListLabel("LoanStatus", status), T("rpt.all")), True
    Rpt_Table Array("rpt.loanno", "rpt.memberno", "rpt.name", "rpt.disbursed", "rpt.amount", "rpt.outstanding", "rpt.overdue", "rpt.days", "rpt.status"), _
              Rpt_CollToArray(c, 9), "T,T,T,D,M,M,M,I,T", "5,6,7"
    Rpt_Finish
End Sub

Public Sub R_LoanCard(ByVal loanID As String)
    Dim l As Object, a As Variant, i As Long, c As New Collection
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Sub
    a = Data_Select("tblLoanSchedule", "LoanID", loanID)
    If Not IsEmpty(a) Then
        a = Rpt_Sort(a, Data_Col("tblLoanSchedule", "InstNo"))
        For i = 1 To UBound(a, 1)
            c.Add Array(a(i, Data_Col("tblLoanSchedule", "InstNo")), a(i, Data_Col("tblLoanSchedule", "DueDate")), _
                a(i, Data_Col("tblLoanSchedule", "PrincipalDue")), a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue")), _
                NzNum(a(i, Data_Col("tblLoanSchedule", "SavingsDue"))), _
                NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) + _
                    NzNum(a(i, Data_Col("tblLoanSchedule", "SavingsDue"))), _
                NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC"))) + _
                    NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSavings"))), _
                a(i, Data_Col("tblLoanSchedule", "PaidPenalty")), a(i, Data_Col("tblLoanSchedule", "PaidDate")), _
                T("rpt.ss." & NzStr(a(i, Data_Col("tblLoanSchedule", "Status")))))
        Next i
    End If
    Rpt_Begin T("rptn.loancard") & " " & NzStr(l("LoanNo")), Mem_No(NzStr(l("MemberID"))) & " - " & Mem_Name(NzStr(l("MemberID"))) & _
        "  |  " & FmtMoney(l("DisbursedAmount")) & "  |  " & NzNum(l("RatePct")) & "% " & ListLabel("LoanMethod", NzStr(l("Method"))) & _
        "  |  " & T("rpt.resolution") & " " & NzStr(l("ResolutionNo")), True
    Rpt_Table Array("rpt.instno", "rpt.duedate", "rpt.principal", "rpt.sc", "rcpt.lt.LoanSavings", "rpt.instalment", "rpt.paid", _
                    "rpt.penalty", "rpt.paiddate", "rpt.status"), _
              Rpt_CollToArray(c, 10), "I,D,M,M,M,M,M,M,D,T", "3,4,5,6,7,8"
    Rpt_LoanPartyTables loanID
    Rpt_Finish
End Sub

' Loan agreement (printable): parties, amount, rate and basis, instalments, fees, guarantors,
' mortgage / product details, the borrower's promise and signature lines.
Public Sub R_LoanAgreement(ByVal loanID As String)
    Dim l As Object, g As Variant, i As Long, c As New Collection, m As Object, tot As Double, s As Variant, k As Long
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Sub
    Set m = Mem_Get(NzStr(l("MemberID")))
    s = Data_Select("tblLoanSchedule", "LoanID", loanID)
    If Not IsEmpty(s) Then
        For k = 1 To UBound(s, 1)
            tot = tot + NzNum(s(k, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(s(k, Data_Col("tblLoanSchedule", "ServiceChargeDue")))
        Next k
    End If
    Rpt_Begin T("rptn.agreement") & " " & NzStr(l("LoanNo")), FmtDate(IIf(IsDateValue(l("DisburseDate")), l("DisburseDate"), l("ApplyDate")))
    Rpt_PlaceLogo Rpt_Sheet(), Rpt_Sheet().Range("D1"), 40
    Rpt_Pairs Array("rpt.memberno", NzStr(m("MemberNo")), "rpt.name", Mem_Name(NzStr(l("MemberID"))), _
                    "mem.FatherOrHusband", NzStr(m("FatherOrHusband")), "mem.NID", NzStr(m("NID")), "mem.Mobile", NzStr(m("Mobile")), _
                    "mem.PresentAddress", NzStr(m("PresentAddress"))), T("agr.borrower")
    Rpt_Pairs Array(T("hdr.LoanType"), ListLabel("LoanType", NzStr(l("LoanType"))), T("rpt.amount"), _
                    FmtMoney(IIf(NzNum(l("ApprovedAmount")) > 0, l("ApprovedAmount"), l("AppliedAmount"))), _
                    T("rpt.rate"), NzNum(l("RatePct")) & "% " & ListLabel("LoanMethod", NzStr(l("Method"))) & " (" & ListLabel("RateBasis", Loan_RateBasis(l)) & ")", _
                    T("rpt.frequency"), ListLabel("Frequency", NzStr(l("Frequency"))) & " x " & NzNum(l("Installments")), _
                    T("rpt.instalment"), FmtMoney(NzNum(l("InstallmentAmount"))), T("rpt.totalpayable"), FmtMoney(tot), _
                    T("hdr.SavingsPerInst"), FmtMoney(NzNum(l("SavingsPerInst"))), T("rpt.procfee"), FmtMoney(Loan_FeeTotal(loanID)), _
                    T("hdr.InsuranceFee"), FmtMoney(NzNum(l("InsuranceFee"))), T("hdr.ProductDetails"), NzStr(l("ProductDetails")), _
                    T("hdr.MortgageDetails"), NzStr(l("MortgageDetails")), T("loan.purpose"), NzStr(l("Purpose"))), T("agr.terms")
    Rpt_LoanPartyTables loanID                     ' v1.9.0: guarantor 1 / 2 and references 1 / 2
    Rpt_Text T("agr.promise"), False, 4
    Rpt_Finish
End Sub

' SMS list: members with something due on a date - mobile, name, amount and a ready message
' (Excel button in the report picker saves it for an SMS tool).
Public Sub R_SmsList(ByVal d As Object)
    Dim e As Variant, i As Long, c As New Collection, off As String, ar As String
    If d.Exists("OPT_officer") Then off = NzStr(d("OPT_officer"))
    If d.Exists("OPT_area") Then ar = NzStr(d("OPT_area"))
    e = Fld_DueRows(off, ar, d("D2"), True)
    If Not IsEmpty(e) Then
        For i = 1 To UBound(e, 1)
            If LenB(NzStr(e(i, FD_MOBILE))) > 0 Then
                c.Add Array(NzStr(e(i, FD_MOBILE)), NzStr(e(i, FD_NAME)), NzNum(e(i, FD_TOTAL)), _
                    TF("sms.text", NzStr(e(i, FD_NAME)), FmtMoney(NzNum(e(i, FD_TOTAL))), FmtDate(d("D2")), _
                       Setting_Get("OrgName_" & Lang_Current(), Setting_Get("OrgName_bn"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.sms"), FmtDate(d("D2")), True
    Rpt_Table Array("rpt.mobile", "rpt.name", "rpt.amount", "rpt.message"), Rpt_CollToArray(c, 4), "T,T,M,T", "3"
    Rpt_Finish False
End Sub

' Instalments falling due between d1 and d2 that are not fully paid (today = d1 = d2; this week = 7 days).
Public Sub R_DueList(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, loans As Object, l As Object, unpaid As Double, dd As Double, lid As String
    Set loans = NewDict()
    a = Data_GetAll("tblLoanSchedule")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dd = NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate")))
            If dd >= CDbl(d1) And dd <= CDbl(d2) And NzNum(a(i, Data_Col("tblLoanSchedule", "IsVoid"))) = 0 Then
                unpaid = NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) _
                       - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal"))) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC")))
                lid = NzStr(a(i, Data_Col("tblLoanSchedule", "LoanID")))
                If unpaid > 0.001 Then
                    Set l = Data_GetRecord("tblLoans", lid)
                    If NzStr(l("Status")) = "Active" Then
                        c.Add Array(dd, NzStr(l("LoanNo")), Mem_No(NzStr(l("MemberID"))), Mem_Name(NzStr(l("MemberID"))), _
                            AreaName(NzStr(Mem_Get(NzStr(l("MemberID")))("AreaID"))), a(i, Data_Col("tblLoanSchedule", "InstNo")), unpaid)
                    End If
                End If
            End If
        Next i
    End If
    Rpt_Begin T("rptn.duelist"), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.duedate", "rpt.loanno", "rpt.memberno", "rpt.name", "rpt.area", "rpt.instno", "rpt.amount"), _
              Rpt_Sort(Rpt_CollToArray(c, 7), 1), "D,T,T,T,T,I,M", "7"
    Rpt_Finish
End Sub

Private Function AreaName(ByVal areaID As String) As String
    Dim r As Object
    If LenB(areaID) = 0 Then Exit Function
    Set r = Data_GetRecord("tblAreas", areaID)
    If Not r Is Nothing Then AreaName = NzStr(r("AreaName"))
End Function

Public Sub R_Ageing(ByVal asOf As Date)
    Dim a As Variant, i As Long, c As New Collection, b() As Double, par As Double, days As Long, od As Double, outP As Double, tot As Double
    par = Loan_Portfolio(asOf, b)
    a = Data_Select("tblLoans", "Status", "Active")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            days = Loan_DaysOverdue(NzStr(a(i, 1)), asOf, od)
            If days > 0 Then
                outP = Loan_OutstandingPrincipal(NzStr(a(i, 1)))
                c.Add Array(NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), Mem_Name(NzStr(a(i, Data_Col("tblLoans", "MemberID")))), _
                    days, Loan_BucketLabel(Loan_AgeBucket(days)), od, outP)
            End If
        Next i
    End If
    tot = b(0) + b(1) + b(2) + b(3) + b(4)
    Rpt_Begin T("rptn.ageing"), TF("rpt.asof", FmtDate(asOf))
    Rpt_Pairs Array(Loan_BucketLabel(0), CDbl(b(0)), Loan_BucketLabel(1), CDbl(b(1)), Loan_BucketLabel(2), CDbl(b(2)), _
                    Loan_BucketLabel(3), CDbl(b(3)), Loan_BucketLabel(4), CDbl(b(4)), "rpt.totaloutstanding", tot), T("rpt.portfolio"), "M"
    Rpt_Pairs Array(TF("rpt.parn", Loan_AgeLimit(1)), Format$(par, "0.00") & " %")
    Rpt_Table Array("rpt.loanno", "rpt.name", "rpt.days", "rpt.bucket", "rpt.overdue", "rpt.outstanding"), _
              Rpt_Sort(Rpt_CollToArray(c, 6), 3), "T,T,I,T,M,M", "5,6"
    Rpt_Finish
End Sub

'=== Collection reports ==============================================================
Public Sub R_DailyCollection(ByVal d As Date)
    Dim a As Variant, i As Long, c As New Collection
    a = Data_GetAll("tblReceipts")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If Int(NzNum(a(i, Data_Col("tblReceipts", "ReceiptDate")))) = CLng(d) And NzNum(a(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then
                c.Add Array(NzStr(a(i, Data_Col("tblReceipts", "ReceiptNo"))), Mem_No(NzStr(a(i, Data_Col("tblReceipts", "MemberID")))), _
                    NzStr(a(i, Data_Col("tblReceipts", "PayerName"))), ListLabel("PayMode", NzStr(a(i, Data_Col("tblReceipts", "PayMode")))), _
                    NzStr(a(i, Data_Col("tblReceipts", "TrxRef"))), NzStr(a(i, Data_Col("tblReceipts", "CollectedBy"))), _
                    NzNum(a(i, Data_Col("tblReceipts", "TotalAmount"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.dailycollection"), FmtDate(d), True
    Rpt_Table Array("rpt.receiptno", "rpt.memberno", "rpt.name", "rpt.paymode", "rpt.trxref", "rpt.collector", "rpt.amount"), _
              Rpt_CollToArray(c, 7), "T,T,T,T,T,T,M", "7"
    Rpt_Finish
End Sub

Public Sub R_CollectorCollection(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, d As Object, k As Variant, c As New Collection, key As String, dt As Double
    Set d = NewDict()
    a = Data_GetAll("tblReceipts")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblReceipts", "ReceiptDate")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) And NzNum(a(i, Data_Col("tblReceipts", "IsVoid"))) = 0 Then
                If Sec_Role() = ROLE_COLLECTOR And NzStr(a(i, Data_Col("tblReceipts", "CollectedBy"))) <> Sec_UserName() Then GoTo NextR
                key = NzStr(a(i, Data_Col("tblReceipts", "CollectedBy"))) & "|" & NzStr(a(i, Data_Col("tblReceipts", "AreaID")))
                If d.Exists(key) Then
                    d(key) = Array(d(key)(0) + 1, d(key)(1) + NzNum(a(i, Data_Col("tblReceipts", "TotalAmount"))))
                Else
                    d(key) = Array(1, NzNum(a(i, Data_Col("tblReceipts", "TotalAmount"))))
                End If
            End If
NextR:
        Next i
    End If
    For Each k In d.Keys
        c.Add Array(Split(k, "|")(0), AreaName(CStr(Split(k, "|")(1))), d(k)(0), d(k)(1))
    Next k
    Rpt_Begin T("rptn.collector"), Rpt_Period(d1, d2)
    Rpt_Table Array("rpt.collector", "rpt.area", "rpt.count", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c, 4), 1), "T,T,I,M", "3,4"
    Rpt_Finish
End Sub

'=== Colony reports ==================================================================
Public Sub R_BillDues(ByVal asOf As Date)
    Dim a As Variant, i As Long, c As New Collection, outS As Double, u As Object
    a = Data_GetAll("tblBills")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            outS = NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount")))
            If outS > 0.001 And NzNum(a(i, Data_Col("tblBills", "IsVoid"))) = 0 And NzNum(a(i, Data_Col("tblBills", "DueDate"))) <= CDbl(asOf) Then
                Set u = Data_GetRecord("tblUnits", NzStr(a(i, Data_Col("tblBills", "UnitID"))))
                c.Add Array(IIf(u Is Nothing, "", NzStr(u("UnitNo"))), Mem_Name(NzStr(a(i, Data_Col("tblBills", "MemberID")))), _
                    NzStr(a(i, Data_Col("tblBills", "BillMonth"))), HeadName(NzStr(a(i, Data_Col("tblBills", "HeadID")))), _
                    a(i, Data_Col("tblBills", "DueDate")), outS)
            End If
        Next i
    End If
    Rpt_Begin T("rptn.billdues"), TF("rpt.asof", FmtDate(asOf))
    Rpt_Table Array("rpt.unit", "rpt.name", "rpt.month", "rpt.head", "rpt.duedate", "rpt.amount"), Rpt_Sort(Rpt_CollToArray(c, 6), 1), "T,T,T,T,D,M", "6"
    Rpt_Finish
End Sub

Private Function HeadName(ByVal headID As String) As String
    Dim r As Object
    Set r = Data_GetRecord("tblBillHeads", headID)
    If r Is Nothing Then Exit Function
    If Lang_Current() = "en" Then HeadName = NzStr(r("Name_en")) Else HeadName = NzStr(r("Name_bn"))
End Function

' Bills of a month, perPage (2 or 4) per A4 page, with previous dues.
Public Sub R_BillsPrint(ByVal billMonth As String, ByVal perPage As Long)
    Dim a As Variant, i As Long, units As Object, k As Variant, n As Long, r As Long, u As Object, tot As Double
    Dim lines As Collection, it As Variant, prev As Double, blockRows As Long
    If perPage <> 4 Then perPage = 2
    blockRows = IIf(perPage = 2, 24, 12)
    Set units = NewDict()
    a = Data_Select("tblBills", "BillMonth", billMonth)
    Rpt_Begin T("rptn.bills") & " " & billMonth, "", False
    Rpt_Sheet().Range("A1:D4").Clear                      ' drop the standard report heading (each bill has its own)
    If IsEmpty(a) Then Rpt_Sheet().Range("A1").Value2 = T("rpt.nodata"): Rpt_Finish False: Exit Sub
    For i = 1 To UBound(a, 1)
        k = NzStr(a(i, Data_Col("tblBills", "UnitID")))
        If Not units.Exists(k) Then units.Add k, New Collection
        units(k).Add Array(HeadName(NzStr(a(i, Data_Col("tblBills", "HeadID")))), NzNum(a(i, Data_Col("tblBills", "Amount"))), _
                           NzStr(a(i, Data_Col("tblBills", "MemberID"))), a(i, Data_Col("tblBills", "DueDate")), NzStr(a(i, Data_Col("tblBills", "BillNo"))))
    Next i
    r = 1
    For Each k In units.Keys
        Set lines = units(k)
        Set u = Data_GetRecord("tblUnits", CStr(k))
        tot = 0
        Rpt_Sheet().Cells(r, 1).Value2 = Setting_Get("OrgName_bn"): Rpt_Sheet().Cells(r, 1).Font.Bold = True: Rpt_Sheet().Cells(r, 1).Font.Size = 13
        Rpt_Sheet().Cells(r + 1, 1).Value2 = T("rptn.bills") & " - " & billMonth       ' bill nos. are printed per line
        Rpt_Sheet().Cells(r + 2, 1).Value2 = T("rpt.unit") & ": " & IIf(u Is Nothing, "", NzStr(u("UnitNo")) & " " & NzStr(u("BlockRoadMarket"))) & _
            "   " & T("rpt.name") & ": " & Mem_Name(CStr(lines(1)(2)))
        n = r + 3
        For Each it In lines
            Rpt_Sheet().Cells(n, 1).Value2 = it(0): Rpt_Sheet().Cells(n, 2).Value2 = it(4)        ' each head has its own bill no.
            Rpt_Sheet().Cells(n, 3).Value2 = it(1): Rpt_Sheet().Cells(n, 3).NumberFormat = MoneyNumberFormat()
            tot = tot + it(1): n = n + 1
        Next it
        prev = Bill_MemberDues(CStr(lines(1)(2))) - tot
        If prev > 0 Then
            Rpt_Sheet().Cells(n, 1).Value2 = T("rpt.previousdues"): Rpt_Sheet().Cells(n, 3).Value2 = prev: Rpt_Sheet().Cells(n, 3).NumberFormat = MoneyNumberFormat()
            n = n + 1
        Else
            prev = 0
        End If
        Rpt_Sheet().Cells(n, 1).Value2 = T("rpt.total"): Rpt_Sheet().Cells(n, 3).Value2 = tot + prev
        Rpt_Sheet().Cells(n, 3).NumberFormat = MoneyNumberFormat(): Rpt_Sheet().Range(Rpt_Sheet().Cells(n, 1), Rpt_Sheet().Cells(n, 3)).Font.Bold = True
        Rpt_Sheet().Cells(n + 1, 1).Value2 = T("rpt.inwords") & ": " & AmountInWords(tot + prev)
        Rpt_Sheet().Cells(n + 2, 1).Value2 = T("rpt.duedate") & ": " & FmtDate(lines(1)(3)) & "   " & T("rpt.latefeenote")
        Rpt_Sheet().Range(Rpt_Sheet().Cells(r, 1), Rpt_Sheet().Cells(n + 3, 4)).BorderAround xlContinuous, xlMedium
        r = r + blockRows
        If ((r - 1) \ blockRows) Mod perPage = 0 Then Rpt_Sheet().HPageBreaks.Add Rpt_Sheet().Cells(r, 1)
    Next k
    Rpt_SetCols 4
    Rpt_Finish False
End Sub

Public Sub R_DuesNotice(ByVal memberID As String)
    Dim m As Object, dues As Double
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Sub
    dues = Bill_MemberDues(memberID)
    Rpt_Begin T("rptn.notice"), FmtDate(Date)
    Rpt_Text TF("rpt.noticetext", NzStr(m("NameBn")), NzStr(m("MemberNo")), FmtMoney(dues), AmountInWords(dues), FmtDate(Date + 15)), False, 6
    Rpt_Finish
End Sub

Public Sub R_UnitLedger(ByVal unitID As String)
    Dim a As Variant, i As Long, c As New Collection, u As Object
    Set u = Data_GetRecord("tblUnits", unitID)
    If u Is Nothing Then Exit Sub
    a = Data_Select("tblBills", "UnitID", unitID)
    If Not IsEmpty(a) Then
        a = Rpt_Sort(a, Data_Col("tblBills", "BillMonth"))
        For i = 1 To UBound(a, 1)
            c.Add Array(NzStr(a(i, Data_Col("tblBills", "BillMonth"))), HeadName(NzStr(a(i, Data_Col("tblBills", "HeadID")))), _
                NzNum(a(i, Data_Col("tblBills", "Amount"))), NzNum(a(i, Data_Col("tblBills", "PaidAmount"))), _
                NzNum(a(i, Data_Col("tblBills", "LateFee"))), NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount"))))
        Next i
    End If
    Rpt_Begin T("rptn.unitledger"), NzStr(u("UnitNo")) & " " & NzStr(u("BlockRoadMarket"))
    Rpt_Table Array("rpt.month", "rpt.head", "rpt.billed", "rpt.paid", "rpt.latefee", "rpt.due"), Rpt_CollToArray(c, 6), "T,T,M,M,M,M", "3,4,5,6"
    Rpt_Finish
End Sub

'=== Year-end, committee, audit ========================================================
Public Sub R_ProfitDistribution(ByVal yearEndID As String)
    Dim y As Object
    Set y = Data_GetRecord("tblYearEnd", yearEndID)
    If y Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.distribution"), NzStr(y("FY")) & "  |  " & T("rpt.agmres") & " " & NzStr(y("AGMResolutionNo"))
    Rpt_Pairs Array("rpt.totalincome", NzNum(y("TotalIncome")), "rpt.totalexpense", NzNum(y("TotalExpense")), _
                    "rpt.netprofit", NzNum(y("NetProfit")), "rpt.reserve", NzNum(y("Reserve")), "rpt.badloan", NzNum(y("BadLoan")), _
                    "rpt.cdf", NzNum(y("CDF")), "rpt.otherfunds", NzNum(y("OtherFunds")), "rpt.lossoffset", NzNum(y("LossOffset")), _
                    "rpt.dividend", NzNum(y("Dividend")), "rpt.undistributed", NzNum(y("Undistributed"))), , "M"
    Rpt_Finish
End Sub

Public Sub R_DividendList(ByVal yearEndID As String)
    Dim a As Variant, i As Long, c As New Collection
    a = Data_Select("tblDividends", "YearEndID", yearEndID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            c.Add Array(Mem_No(NzStr(a(i, Data_Col("tblDividends", "MemberID")))), Mem_Name(NzStr(a(i, Data_Col("tblDividends", "MemberID")))), _
                NzNum(a(i, Data_Col("tblDividends", "ShareWeight"))), NzNum(a(i, Data_Col("tblDividends", "Amount"))), _
                NzStr(a(i, Data_Col("tblDividends", "Status"))), a(i, Data_Col("tblDividends", "PaidDate")))
        Next i
    End If
    Rpt_Begin T("rptn.dividends"), NzStr(Data_GetRecord("tblYearEnd", yearEndID)("FY"))
    Rpt_Table Array("rpt.memberno", "rpt.name", "rpt.shares", "rpt.amount", "rpt.status", "rpt.paiddate"), Rpt_CollToArray(c, 6), "T,T,N,M,T,D", "3,4"
    Rpt_Finish
End Sub

' Annual statistics for the cooperative office.
Public Sub R_AnnualStats(ByVal anyDateInFY As Date)
    Dim fs As Date, fe As Date, a As Variant, i As Long, adm As Long, lft As Long, dis As Double, rec As Double, mv As Object, k As Variant
    Dim inc As Double, ex As Double, ad As Double, sd As Double
    fs = FYStart(anyDateInFY): fe = YE_FYEnd(fs)
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            ad = NzNum(a(i, Data_Col("tblMembers", "AdmissionDate"))): sd = NzNum(a(i, Data_Col("tblMembers", "StatusDate")))
            If ad >= CDbl(fs) And ad <= CDbl(fe) Then adm = adm + 1
            If NzStr(a(i, Data_Col("tblMembers", "Status"))) <> "Active" And sd >= CDbl(fs) And sd <= CDbl(fe) Then lft = lft + 1
        Next i
    End If
    a = Data_GetAll("tblLoans")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            ad = NzNum(a(i, Data_Col("tblLoans", "DisburseDate")))
            If ad >= CDbl(fs) And ad <= CDbl(fe) And NzStr(a(i, Data_Col("tblLoans", "ParentLoanID"))) = "" Then dis = dis + NzNum(a(i, Data_Col("tblLoans", "DisbursedAmount")))
        Next i
    End If
    Set mv = Movements(fs, fe)
    For Each k In mv.Keys
        If k = ACC_LOAN Then rec = rec + mv(k)(1)
        If Acc_Type(CStr(k)) = "Income" Then inc = inc + mv(k)(1) - mv(k)(0)
        If Acc_Type(CStr(k)) = "Expense" Then ex = ex + mv(k)(0) - mv(k)(1)
    Next k
    Rpt_Begin T("rptn.annualstats"), FYLabel(fs) & "  |  " & Rpt_Period(fs, fe)
    Rpt_Pairs Array("rpt.st.members", Mem_Count("Active"), "rpt.st.admitted", adm, "rpt.st.left", lft, _
                    "rpt.st.sharecap", FmtMoney(Shr_TotalCapital()), "rpt.st.savings", FmtMoney(Sav_GrandTotal()), _
                    "rpt.st.disbursed", FmtMoney(dis), "rpt.st.recovered", FmtMoney(rec), "rpt.st.outstanding", FmtMoney(Loan_TotalOutstanding()), _
                    "rpt.totalincome", FmtMoney(inc), "rpt.totalexpense", FmtMoney(ex), "rpt.netprofit", FmtMoney(inc - ex), _
                    "rpt.st.reservefund", FmtMoney(-Acc_Balance(Acc_For("RESERVE_FUND"), fe)))
    Rpt_Finish
End Sub

Public Sub R_Committee()
    Rpt_Begin T("rptn.committee"), TF("rpt.asof", FmtDate(Date))
    Rpt_Table Array("rpt.id", "rpt.post", "rpt.name", "rpt.term"), Rpt_ZeroToOne(Cmt_Current(Date)), "T,T,T,T"
    Rpt_Finish
End Sub


Public Sub R_MeetingNotice(ByVal meetingID As String)
    Dim m As Object
    Set m = Data_GetRecord("tblMeetings", meetingID)
    If m Is Nothing Then Exit Sub
    Rpt_Begin T("rptn.meetingnotice") & " - " & ListLabel("MeetingType", NzStr(m("MeetingType"))), T("rpt.memono") & " " & NzStr(m("MeetingNo")) & "  |  " & FmtDate(Date)
    Rpt_Text TF("rpt.meetingtext", ListLabel("MeetingType", NzStr(m("MeetingType"))), FmtDate(m("MeetingDate")), NzStr(m("Venue"))), False, 3
    Rpt_Text T("rpt.agenda") & ":" & vbLf & NzStr(m("Agenda")), False, 8
    Rpt_Finish
End Sub

Public Sub R_Resolutions(ByVal d1 As Date, ByVal d2 As Date)
    Dim a As Variant, i As Long, c As New Collection, dt As Double
    a = Data_GetAll("tblResolutions")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            dt = NzNum(a(i, Data_Col("tblResolutions", "ResDate")))
            If dt >= CDbl(d1) And dt <= CDbl(d2) And NzNum(a(i, Data_Col("tblResolutions", "IsVoid"))) = 0 Then
                c.Add Array(NzStr(a(i, Data_Col("tblResolutions", "ResolutionNo"))), dt, NzStr(a(i, Data_Col("tblResolutions", "Subject"))), _
                    NzStr(a(i, Data_Col("tblResolutions", "ResolutionText"))))
            End If
        Next i
    End If
    Rpt_Begin T("rptn.resolutions"), Rpt_Period(d1, d2), True
    Rpt_Table Array("rpt.resolution", "rpt.date", "rpt.subject", "rpt.text"), Rpt_Sort(Rpt_CollToArray(c, 4), 2), "T,D,T,T"
    Rpt_Sheet().Columns(4).ColumnWidth = 60
    Rpt_Finish
End Sub



' Printable area collection sheet (TRADER): members of an area with loan instalment and savings due.
' (v1.8.0: kept for old callers; the sheet is R_CollectionSheet2 with officer / group filters)
Public Sub R_CollectionSheet(ByVal areaID As String, ByVal d As Date)
    Dim p As Object
    Set p = NewDict()
    p("D2") = d: p("OPT_area") = areaID: p("OPT_officer") = ""
    R_CollectionSheet2 p
End Sub

'=== Money receipt (A5 or 80 mm) ========================================================
Public Sub R_Receipt(ByVal receiptID As String)
    Dim h As Object, a As Variant, i As Long, s As Worksheet, r As Long, narrow As Boolean, m As Object
    Set h = Data_GetRecord("tblReceipts", receiptID)
    If h Is Nothing Then Exit Sub
    mLastReceipt = receiptID
    narrow = (Setting_Get("ReceiptFormat", "A5") = "80MM")
    Set s = WS("rptReceipt")
    Application.ScreenUpdating = False
    Sheet_Unprotect s
    s.Cells.Clear
    s.Cells.Font.Name = UI_Font(): s.Cells.Font.Size = IIf(narrow, 9, 11)
    s.Columns("A").ColumnWidth = IIf(narrow, 24, 46): s.Columns("B").ColumnWidth = IIf(narrow, 12, 18)
    s.Range("A1").Value2 = Setting_Get("OrgName_" & Lang_Current(), Setting_Get("OrgName_bn"))
    s.Range("A1").Font.Bold = True: s.Range("A1").Font.Size = IIf(narrow, 11, 14)
    s.Range("A2").Value2 = Setting_Get("Address_bn") & IIf(LenB(Setting_Get("Phone")) > 0, "  " & Setting_Get("Phone"), "")
    s.Range("A3").Value2 = T("rptn.receipt") & IIf(NzNum(h("IsVoid")) <> 0, "  (" & T("rpt.void") & ")", "")
    s.Range("A3").Font.Bold = True
    s.Range("A4").Value2 = T("rpt.receiptno") & ": " & NzStr(h("ReceiptNo"))
    s.Range("A5").Value2 = T("rpt.date") & ": " & FmtDate(h("ReceiptDate"))
    If LenB(NzStr(h("MemberID"))) > 0 Then
        Set m = Mem_Get(NzStr(h("MemberID")))
        s.Range("A6").Value2 = T("rpt.memberno") & ": " & NzStr(m("MemberNo")) & "  " & NzStr(m("NameBn"))
    Else
        s.Range("A6").Value2 = T("rpt.name") & ": " & NzStr(h("PayerName"))
    End If
    s.Range("A8").Value2 = T("rpt.particulars"): s.Range("B8").Value2 = T("rpt.amount")
    s.Range("A8:B8").Font.Bold = True
    s.Range("A8:B8").Borders(xlEdgeBottom).LineStyle = xlContinuous
    r = 9
    a = Data_Select("tblReceiptLines", "ReceiptID", receiptID, True)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            s.Cells(r, 1).Value2 = Rcpt_LineLabel(NzStr(a(i, Data_Col("tblReceiptLines", "LineType"))), NzStr(a(i, Data_Col("tblReceiptLines", "RefID")))) & _
                IIf(NzStr(a(i, Data_Col("tblReceiptLines", "LineType"))) = "Other", " - " & Acc_Name(NzStr(a(i, Data_Col("tblReceiptLines", "AccountCode")))), "")
            s.Cells(r, 2).Value2 = NzNum(a(i, Data_Col("tblReceiptLines", "Amount")))
            r = r + 1
        Next i
    End If
    s.Cells(r, 1).Value2 = T("rpt.total"): s.Cells(r, 2).Value2 = NzNum(h("TotalAmount"))
    s.Range(s.Cells(r, 1), s.Cells(r, 2)).Font.Bold = True
    s.Range(s.Cells(r, 1), s.Cells(r, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
    s.Range(s.Cells(9, 2), s.Cells(r, 2)).NumberFormat = MoneyNumberFormat()
    s.Cells(r + 1, 1).Value2 = T("rpt.inwords") & ": " & AmountInWords(h("TotalAmount"))
    s.Cells(r + 1, 1).WrapText = True
    s.Range(s.Cells(r + 1, 1), s.Cells(r + 1, 2)).Merge
    s.Rows(r + 1).RowHeight = IIf(narrow, 36, 30)
    s.Cells(r + 2, 1).Value2 = T("rpt.paymode") & ": " & ListLabel("PayMode", NzStr(h("PayMode"))) & _
        IIf(LenB(NzStr(h("TrxRef"))) > 0, "  " & T("rpt.trxref") & ": " & NzStr(h("TrxRef")), "")
    s.Cells(r + 3, 1).Value2 = T("rpt.collector") & ": " & NzStr(h("CollectedBy"))
    s.Cells(r + 6, 1).Value2 = T("rpt.sig.receiver")
    s.Cells(r + 6, 1).Borders(xlEdgeTop).LineStyle = xlContinuous
    Rpt_PlaceLogo s, s.Cells(1, 2), IIf(narrow, 34, 46)        ' society logo (Settings > SocietyLogo), when set
    On Error Resume Next
    Application.PrintCommunication = False
    With s.PageSetup
        If Not narrow Then .PaperSize = xlPaperA5
        .Orientation = xlPortrait
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .LeftMargin = Application.CentimetersToPoints(IIf(narrow, 0.2, 1))
        .RightMargin = Application.CentimetersToPoints(IIf(narrow, 0.2, 1))
        .TopMargin = Application.CentimetersToPoints(IIf(narrow, 0.2, 1))
        .BottomMargin = Application.CentimetersToPoints(IIf(narrow, 0.2, 1))
        .PrintArea = s.Range(s.Cells(1, 1), s.Cells(r + 6, 2)).Address
    End With
    Application.PrintCommunication = True
    On Error GoTo 0
    Sheet_ProtectLater s
    s.Visible = xlSheetVisible
    s.Activate
    ActiveWindow.DisplayGridlines = False
    Application.ScreenUpdating = True
    Rpt_SetTitle T("rptn.receipt") & " " & NzStr(h("ReceiptNo"))
End Sub

' Society logo (Settings > SocietyLogo) at the top right of a print sheet; old logos removed first.
Public Sub Rpt_PlaceLogo(ByVal s As Worksheet, ByVal anchor As Range, ByVal h As Double)
    Dim p As String, shp As Shape, i As Long
    On Error Resume Next
    For i = s.Shapes.Count To 1 Step -1
        If s.Shapes(i).Name = "soc_logo" Then s.Shapes(i).Delete
    Next i
    p = Setting_Get("SocietyLogo", "")
    If LenB(p) = 0 Then Exit Sub
    If Not FileExists(p) Then Exit Sub
    Set shp = s.Shapes.AddPicture(p, msoFalse, msoTrue, anchor.Left, anchor.Top, -1, -1)
    If shp Is Nothing Then Exit Sub
    shp.Name = "soc_logo"
    shp.LockAspectRatio = msoTrue
    shp.Height = h
    shp.Left = anchor.Left + anchor.Width - shp.Width
    shp.Placement = xlMove
End Sub

' AGM pack: income and expenditure, balance sheet, distribution, dividend list, committee - each to PDF.
Public Function R_AGMPack(ByVal yearEndID As String) As String
    Dim y As Object, f As String
    Set y = Data_GetRecord("tblYearEnd", yearEndID)
    If y Is Nothing Then Exit Function
    On Error GoTo Done
    Application.Cursor = xlWait                          ' six PDFs take half a minute: show that it is working
    Application.StatusBar = T("rptn.agmpack") & " 1/6": R_IncomeExpenditure CDate(y("FYStart")), CDate(y("FYEnd")): f = Rpt_ExportPdfQuiet()
    Application.StatusBar = T("rptn.agmpack") & " 2/6": R_BalanceSheet CDate(y("FYEnd")): Rpt_ExportPdfQuiet
    Application.StatusBar = T("rptn.agmpack") & " 3/6": R_ProfitDistribution yearEndID: Rpt_ExportPdfQuiet
    Application.StatusBar = T("rptn.agmpack") & " 4/6": R_DividendList yearEndID: Rpt_ExportPdfQuiet
    Application.StatusBar = T("rptn.agmpack") & " 5/6": R_AnnualStats CDate(y("FYEnd")): Rpt_ExportPdfQuiet
    Application.StatusBar = T("rptn.agmpack") & " 6/6": R_Committee: Rpt_ExportPdfQuiet
    R_AGMPack = Backup_Folder() & "\Reports"
Done:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If Err.Number <> 0 Then Err.Raise Err.Number, "R_AGMPack", Err.Description
End Function

' Kit hook (frmPrintAsk after a receipt): "member mobile|chat text|line on top of the popup".
Public Function App_ShareInfo(ByVal sheetCode As String) As String
    Dim h As Object, m As Object, mob As String, nm As String, org As String, a As Variant, i As Long
    Dim l As Object, closed As String
    On Error GoTo Done
    If sheetCode <> "rptReceipt" Or LenB(mLastReceipt) = 0 Then Exit Function
    Set h = Data_GetRecord("tblReceipts", mLastReceipt)
    If h Is Nothing Then Exit Function
    nm = NzStr(h("PayerName"))
    If LenB(NzStr(h("MemberID"))) > 0 Then
        Set m = Mem_Get(NzStr(h("MemberID")))
        mob = NzStr(m("Mobile")): nm = NzStr(m("NameBn"))
    End If
    org = Setting_Get("OrgName_" & Lang_Current(), Setting_Get("OrgName_bn"))
    a = Data_Select("tblReceiptLines", "ReceiptID", mLastReceipt, True)   ' a loan this receipt paid off
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblReceiptLines", "LineType"))) = "Loan" Then
                Set l = Data_GetRecord("tblLoans", NzStr(a(i, Data_Col("tblReceiptLines", "RefID"))))
                If Not l Is Nothing Then
                    If NzStr(l("Status")) = "Closed" Then closed = closed & " " & TF("loan.closednow", NzStr(l("LoanNo")))
                End If
            End If
        Next i
    End If
    App_ShareInfo = Replace(mob, "|", " ") & "|" & _
        Replace(TF("pa.msg", org, NzStr(h("ReceiptNo")), FmtDate(h("ReceiptDate")), FmtMoney(NzNum(h("TotalAmount"))), nm), "|", " ") & "|" & _
        Replace(TF("pa.rcptinfo", NzStr(h("ReceiptNo")), nm, FmtMoney(NzNum(h("TotalAmount")))) & closed, "|", " ")
Done:
End Function
