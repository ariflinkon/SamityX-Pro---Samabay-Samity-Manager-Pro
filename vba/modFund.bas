Attribute VB_Name = "modFund"
'===============================================================================
' modFund (v1.8.0) - insurance / welfare fund.
' In: the insurance fee of each loan (tblLoanProducts.InsuranceFeePct) is taken at
'     disbursement and credited to the fund (account role INSURANCE_FUND).
' Out: when a borrower dies, the loan's outstanding principal is settled from the fund:
'     JV  Dr insurance fund  /  Cr loans to members (that loan).
'     The loan gets status DeathAdjusted (closed, never counted as a bad loan) and the
'     adjustment is kept in tblFundAdjust (the register). Unpaid service charge of
'     that loan lapses (cash basis: it was never booked as income).
' Void of an adjustment = reversing voucher, loan active again.
'===============================================================================
Option Explicit

' Credit balance of the fund (what is available).
Public Function Fund_Balance(ByVal asOf As Date) As Double
    Fund_Balance = -CDbl(Acc_Balance(Acc_For("INSURANCE_FUND"), asOf))
End Function

' Fees credited to the fund between two dates (inflow only).
Public Function Fund_Collected(ByVal d1 As Date, ByVal d2 As Date) As Double
    Dim a As Variant, i As Long, acc As String, cA As Long, cD As Long, cC As Long, d As Double
    acc = Acc_For("INSURANCE_FUND")
    a = Data_GetAll("tblVoucherLines")
    If IsEmpty(a) Then Exit Function
    cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
    cC = Data_Col("tblVoucherLines", "Credit")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cA)) = acc Then
            d = NzNum(a(i, cD))
            If d >= CDbl(d1) And d <= CDbl(d2) Then Fund_Collected = Fund_Collected + NzNum(a(i, cC))
        End If
    Next i
End Function

' Settles the outstanding principal of a deceased borrower's loan from the fund. Returns AdjID.
Public Function Fund_DeathAdjust(ByVal loanID As String, ByVal onDate As Date, ByVal reason As String, _
                                 ByVal note As String) As String
    Dim l As Object, outP As Double, lines As Collection, vid As String, d As Object, id As String, bal As Double
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3400, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 3401, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Active" Then Err.Raise vbObjectError + 3402, , T("loan.err.state")
    outP = Loan_OutstandingPrincipal(loanID)
    If outP <= 0 Then Err.Raise vbObjectError + 3403, , T("loan.err.nothing")
    bal = Fund_Balance(onDate)
    If outP > bal + 0.001 Then Err.Raise vbObjectError + 3404, , TF("fund.err.balance", FmtMoney(bal), FmtMoney(outP))
    If LenB(reason) = 0 Then reason = "Death"
    id = Data_NextID("tblFundAdjust")
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("INSURANCE_FUND"), outP, 0, NzStr(l("MemberID")), "Fund", id
    Post_AddLine lines, ACC_LOAN, 0, outP, NzStr(l("MemberID")), "Loan", loanID
    vid = Post_Voucher(VT_JOURNAL, onDate, TF("fund.narr", NzStr(l("LoanNo")), Mem_Name(NzStr(l("MemberID")))), "Fund", id, lines)
    Set d = NewDict()
    d("AdjID") = id: d("AdjDate") = onDate: d("LoanID") = loanID: d("MemberID") = l("MemberID")
    d("Principal") = outP: d("Reason") = reason: d("VoucherID") = vid: d("Note") = note
    Data_Add "tblFundAdjust", d
    Set d = NewDict()
    d("Status") = "DeathAdjusted": d("CloseDate") = onDate
    Data_Update "tblLoans", loanID, d
    Audit_Log "EDIT", "Loan", loanID, "settled from insurance fund " & outP & " voucher " & vid
    Fund_DeathAdjust = id
End Function

Public Sub Fund_VoidAdjust(ByVal adjID As String)
    Dim r As Object, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3400, , T("post.err.licence")
    Set r = Data_GetRecord("tblFundAdjust", adjID)
    If r Is Nothing Then Exit Sub
    If NzNum(r("IsVoid")) <> 0 Then Err.Raise vbObjectError + 3405, , T("post.err.alreadyvoid")
    Post_Reverse NzStr(r("VoucherID")), T("fund.void")
    Data_Void "tblFundAdjust", adjID
    Set d = NewDict()
    d("Status") = "Active": d("CloseDate") = Empty
    Data_Update "tblLoans", NzStr(r("LoanID")), d
    Loan_InvalidateCache
    Audit_Log "VOID", "FundAdjust", adjID, "loan " & NzStr(r("LoanID")) & " active again"
End Sub
