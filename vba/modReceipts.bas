Attribute VB_Name = "modReceipts"
'===============================================================================
' modReceipts - one receipt collects several dues of one member and posts ONE
' receipt voucher: Dr cash/bank/mobile wallet, Cr each line's account.
' Line types: Share (qty), Savings (RefID = SavAccID), AdmissionFee, FormFee, PassbookFee,
'   Loan (RefID = LoanID; split into Penalty / LoanSC / LoanPrincipal / LoanSavings - the
'   compulsory savings part, credited to the member's compulsory savings account),
'   LoanFee (RefID = LoanID; processing fee of an applied/approved loan, before disbursement),
'   Bill (RefID = BillID; may add a late fee), Other (AccountCode given).
' Receipt number: <prefix>-<FY>-<serial>, serial restarts each financial year.
' Void = reverse the voucher + void receipt, lines and module rows; loan and
' bill paid amounts are then recomputed from the remaining receipts.
'===============================================================================
Option Explicit

Public Const RCPT_NEWVOL As String = "NEW:Voluntary"     ' v2.1.0: savings line for a voluntary account opened with the receipt

Public Function Rcpt_NewLine(ByVal lineType As String, ByVal amount As Double, Optional ByVal refID As String = "", _
                             Optional ByVal qty As Long = 0, Optional ByVal accountCode As String = "", _
                             Optional ByVal note As String = "") As Object
    Dim d As Object
    Set d = NewDict()
    d("LineType") = lineType: d("Amount") = RoundHalfUp(amount, 2): d("RefID") = refID
    d("Qty") = qty: d("AccountCode") = accountCode: d("Note") = note
    Set Rcpt_NewLine = d
End Function

Private Function NextReceiptNo(ByVal d As Date) As String
    NextReceiptNo = Seq_NextAuto("DOC.Receipt." & FYLabel(d), Setting_Get("ReceiptPrefix", "RCP") & "-" & FYLabel(d) & "-", 5)
End Function

' hdr: ReceiptDate, MemberID, PayerName, PayMode, TrxRef, CashBankAccount (optional), Note,
'      OfficerID (optional), CollectedBy (optional, v2.1.0: the field officer when an Admin approves)
' lines: Collection of Rcpt_NewLine dictionaries. Returns ReceiptID.
' checkOnly (v2.1.0): every check of a real posting (lines, accounts, loan / bill plans, period lock,
' back-date limit, Dr = Cr) but nothing is written; returns "". Used before a field collection is
' put in the pending list, so the officer hears about a mistake at once. A "new voluntary savings"
' line (RefID NEW:Voluntary) is accepted here: the account is opened when the Admin approves.
Public Function Rcpt_Post(ByVal hdr As Object, ByVal lines As Collection, Optional ByVal checkOnly As Boolean = False) As String
    Dim rid As String, vid As String, vl As Collection, ln As Object, total As Currency, memberID As String
    Dim rDate As Date, cashAcc As String, plans As Collection, plan As Object, rl As Collection, sid As String
    Dim acc As Object, fee As Double, mname As String, h As Object, d As Object, i As Long, savs As Collection
    Dim feeLoans As Object, msg As String, k As Variant

    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2500, , T("post.err.licence")
    If lines Is Nothing Then Err.Raise vbObjectError + 2501, , T("rcpt.err.nolines")
    If lines.Count = 0 Then Err.Raise vbObjectError + 2501, , T("rcpt.err.nolines")
    If Not IsDateValue(hdr("ReceiptDate")) Then Err.Raise vbObjectError + 2502, , T("post.err.date")
    rDate = CDate(hdr("ReceiptDate"))
    memberID = NzStr(hdr("MemberID"))
    If LenB(memberID) > 0 Then
        If Data_GetRecord("tblMembers", memberID) Is Nothing Then Err.Raise vbObjectError + 2503, , T("mem.err.notfound")
        mname = Mem_Name(memberID)
    Else
        mname = NzStr(hdr("PayerName"))
    End If
    cashAcc = NzStr(hdr("CashBankAccount"))
    If LenB(cashAcc) = 0 Then cashAcc = PayModeAccount(NzStr(hdr("PayMode")))
    If Not Acc_IsCashBank(cashAcc) Then Err.Raise vbObjectError + 2504, , T("post.err.cashacc")
    If LCase$(NzStr(hdr("PayMode"))) <> "cash" And LenB(Trim$(NzStr(hdr("TrxRef")))) = 0 Then
        Err.Raise vbObjectError + 2505, , T("rcpt.err.trxref")
    End If

    ' ---- validate every line and build the voucher lines (no writes yet)
    If Not checkOnly Then rid = Data_NextID("tblReceipts")     ' a check must not use up a receipt ID
    Set vl = Post_NewLines()
    Set plans = New Collection
    Set rl = New Collection
    Set savs = New Collection
    Set feeLoans = NewDict()
    For Each ln In lines
        If ln("Amount") <= 0 Then Err.Raise vbObjectError + 2506, , T("rcpt.err.amount")
        Select Case ln("LineType")
            Case "Share"
                RequireActive memberID
                If ln("Qty") <= 0 Then Err.Raise vbObjectError + 2507, , T("shr.err.qty")
                If Abs(ln("Amount") - RoundHalfUp(ln("Qty") * Shr_FaceValue(), 2)) > 0.001 Then Err.Raise vbObjectError + 2508, , T("rcpt.err.shareamount")
                Post_AddLine vl, ACC_SHARE, 0, ln("Amount"), memberID, "Share", memberID
                AddRL rl, "Share", memberID, ln("Amount"), ACC_SHARE, CStr(ln("Qty"))
            Case "Savings"
                RequireActive memberID
                If checkOnly And NzStr(ln("RefID")) = RCPT_NEWVOL Then
                    Post_AddLine vl, Sav_ProductAccount("Voluntary"), 0, ln("Amount"), memberID, "Savings", ""
                    GoTo NextLine
                End If
                Set acc = Data_GetRecord("tblSavingsAcc", NzStr(ln("RefID")))
                If acc Is Nothing Then Err.Raise vbObjectError + 2509, , T("sav.err.noaccount")
                If NzStr(acc("MemberID")) <> memberID Then Err.Raise vbObjectError + 2510, , T("sav.err.membersonly")
                If NzStr(acc("Status")) <> "Active" Then Err.Raise vbObjectError + 2511, , T("sav.err.closed")
                Post_AddLine vl, Sav_ProductAccount(NzStr(acc("Product"))), 0, ln("Amount"), memberID, "Savings", NzStr(ln("RefID"))
                AddRL rl, "Savings", NzStr(ln("RefID")), ln("Amount"), Sav_ProductAccount(NzStr(acc("Product"))), ""
            Case "AdmissionFee"
                If LenB(memberID) = 0 Then Err.Raise vbObjectError + 2503, , T("mem.err.notfound")
                Post_AddLine vl, Acc_For("ADMISSION_FEE"), 0, ln("Amount"), memberID
                AddRL rl, "AdmissionFee", memberID, ln("Amount"), Acc_For("ADMISSION_FEE"), ""
            Case "Loan"
                Set plan = Loan_PlanPayment(NzStr(ln("RefID")), ln("Amount"), rDate)
                If NzStr(plan("Error")) <> "" Then Err.Raise vbObjectError + 2512, , plan("Error")
                plans.Add plan
                If plan("Penalty") > 0 Then
                    Post_AddLine vl, Acc_For("LOAN_PENALTY"), 0, plan("Penalty"), memberID, "Loan", NzStr(ln("RefID"))
                    AddRL rl, "Penalty", NzStr(ln("RefID")), plan("Penalty"), Acc_For("LOAN_PENALTY"), ""
                End If
                If plan("SC") > 0 Then
                    Post_AddLine vl, Acc_For("LOAN_SC_INCOME"), 0, plan("SC"), memberID, "Loan", NzStr(ln("RefID"))
                    AddRL rl, "LoanSC", NzStr(ln("RefID")), plan("SC"), Acc_For("LOAN_SC_INCOME"), ""
                End If
                If plan("Principal") > 0 Then
                    Post_AddLine vl, ACC_LOAN, 0, plan("Principal"), memberID, "Loan", NzStr(ln("RefID"))
                    AddRL rl, "LoanPrincipal", NzStr(ln("RefID")), plan("Principal"), ACC_LOAN, ""
                End If
                If plan("Savings") > 0 Then                    ' compulsory savings with the instalment
                    sid = Sav_FindAccount(memberID, "Compulsory")
                    If LenB(sid) = 0 Then Err.Raise vbObjectError + 2520, , T("sav.err.nocompulsory")
                    Post_AddLine vl, Sav_ProductAccount("Compulsory"), 0, plan("Savings"), memberID, "Savings", sid
                    AddRL rl, "LoanSavings", NzStr(ln("RefID")), plan("Savings"), Sav_ProductAccount("Compulsory"), sid
                    savs.Add Array(sid, plan("Savings"))
                End If
            Case "LoanFee"
                msg = Loan_FeeCheck(NzStr(ln("RefID")), ln("Amount"))
                If LenB(msg) > 0 Then Err.Raise vbObjectError + 2521, , msg
                If NzStr(Data_GetRecord("tblLoans", NzStr(ln("RefID")))("MemberID")) <> memberID Then Err.Raise vbObjectError + 2522, , T("loan.err.notfound")
                Post_AddLine vl, ACC_LOAN_FEE, 0, ln("Amount"), memberID, "Loan", NzStr(ln("RefID"))
                AddRL rl, "LoanFee", NzStr(ln("RefID")), ln("Amount"), ACC_LOAN_FEE, ""
                feeLoans(NzStr(ln("RefID"))) = 1
            Case "FormFee", "PassbookFee"
                k = IIf(ln("LineType") = "FormFee", "FORM_FEE", "PASSBOOK_FEE")
                Post_AddLine vl, Acc_For(CStr(k)), 0, ln("Amount"), memberID
                AddRL rl, NzStr(ln("LineType")), memberID, ln("Amount"), Acc_For(CStr(k)), NzStr(ln("Note"))
            Case "Bill"
                Set plan = Bill_PlanPayment(NzStr(ln("RefID")), ln("Amount"), rDate)
                If NzStr(plan("Error")) <> "" Then Err.Raise vbObjectError + 2513, , plan("Error")
                fee = plan("LateFee")
                If fee > 0 Then
                    Post_AddLine vl, Acc_For("BILL_LATE_FEE"), 0, fee, memberID, "Bill", NzStr(ln("RefID"))
                    AddRL rl, "LateFee", NzStr(ln("RefID")), fee, Acc_For("BILL_LATE_FEE"), ""
                End If
                If plan("Receivable") > 0 Then
                    Post_AddLine vl, ACC_BILL_RECV, 0, plan("Receivable"), memberID, "Bill", NzStr(ln("RefID"))
                    AddRL rl, "Bill", NzStr(ln("RefID")), plan("Receivable"), ACC_BILL_RECV, ""
                End If
            Case "Other"
                If Not Acc_Exists(NzStr(ln("AccountCode"))) Or Acc_IsCashBank(NzStr(ln("AccountCode"))) Then
                    Err.Raise vbObjectError + 2514, , TF("post.err.account", ln("AccountCode"))
                End If
                Post_AddLine vl, NzStr(ln("AccountCode")), 0, ln("Amount"), memberID, "", "", NzStr(ln("Note"))
                AddRL rl, "Other", "", ln("Amount"), NzStr(ln("AccountCode")), NzStr(ln("Note"))
            Case Else
                Err.Raise vbObjectError + 2515, , T("rcpt.err.linetype")
        End Select
NextLine:
        total = total + CCur(ln("Amount"))
    Next ln
    Post_AddLine vl, cashAcc, CDbl(total), 0, memberID, "", "", NzStr(hdr("PayMode")) & " " & NzStr(hdr("TrxRef"))
    If checkOnly Then
        msg = Post_Validate(VT_RECEIPT, rDate, vl)
        If LenB(msg) > 0 Then Err.Raise vbObjectError + 2102, "Rcpt_Post", msg
        Exit Function
    End If

    ' ---- write: voucher, receipt, lines, module rows
    vid = Post_Voucher(VT_RECEIPT, rDate, TF("rcpt.narr", mname), "Receipts", rid, vl)
    Set h = NewDict()
    h("ReceiptID") = rid
    h("ReceiptNo") = NextReceiptNo(rDate)
    h("ReceiptDate") = rDate: h("MemberID") = memberID: h("PayerName") = mname
    h("TotalAmount") = CDbl(total): h("PayMode") = hdr("PayMode"): h("TrxRef") = Trim$(NzStr(hdr("TrxRef")))
    h("CashBankAccount") = cashAcc: h("CollectedBy") = Sec_UserName(): h("VoucherID") = vid
    If hdr.Exists("CollectedBy") Then
        If LenB(NzStr(hdr("CollectedBy"))) > 0 Then h("CollectedBy") = NzStr(hdr("CollectedBy"))
    End If
    h("Note") = NzStr(hdr("Note"))
    If LenB(memberID) > 0 Then h("AreaID") = NzStr(Data_GetRecord("tblMembers", memberID)("AreaID"))
    If hdr.Exists("OfficerID") Then h("OfficerID") = NzStr(hdr("OfficerID"))
    If LenB(NzStr(h("OfficerID"))) = 0 And LenB(memberID) > 0 Then h("OfficerID") = Mem_Officer(memberID)
    Data_Add "tblReceipts", h
    For Each d In rl: d("ReceiptID") = rid: Next d
    Data_AddMany "tblReceiptLines", rl

    For Each ln In lines
        Select Case ln("LineType")
            Case "Share": Shr_RecordBuy memberID, ln("Qty"), rDate, rid, vid
            Case "Savings": Sav_RecordDeposit NzStr(ln("RefID")), ln("Amount"), rDate, rid, vid
        End Select
    Next ln
    For Each plan In plans
        Loan_ApplyPayment plan, rDate, rid
    Next plan
    For Each k In savs
        Sav_RecordDeposit CStr(k(0)), CDbl(k(1)), rDate, rid, vid
    Next k
    For Each k In feeLoans.Keys
        Loan_RecalcFeePaid CStr(k)
    Next k
    For Each ln In lines                                 ' passbook sold: issue register + member's passbook no.
        If ln("LineType") = "PassbookFee" And LenB(memberID) > 0 Then Pass_Issue memberID, rDate, ln("Amount"), rid
    Next ln
    For Each ln In lines
        If ln("LineType") = "Bill" Then Bill_Recalc NzStr(ln("RefID"))
    Next ln
    Audit_Log "CREATE", "Receipt", rid, h("ReceiptNo") & " " & CStr(CDbl(total))
    Rcpt_Post = rid
End Function

Private Sub RequireActive(ByVal memberID As String)
    If LenB(memberID) = 0 Then Err.Raise vbObjectError + 2503, , T("mem.err.notfound")
    If Not Mem_IsActive(memberID) Then Err.Raise vbObjectError + 2516, , T("sav.err.membersonly")
End Sub

Private Sub AddRL(ByVal rl As Collection, ByVal lineType As String, ByVal refID As String, ByVal amount As Double, _
                  ByVal accountCode As String, ByVal note As String)
    Dim d As Object
    Set d = NewDict()
    d("LineType") = lineType: d("RefID") = refID: d("Amount") = amount: d("AccountCode") = accountCode: d("Note") = note
    rl.Add d
End Sub

' Void a receipt: reversing voucher + void rows; loans and bills recomputed.
Public Sub Rcpt_Void(ByVal receiptID As String, ByVal reason As String)
    Dim h As Object, a As Variant, i As Long, loans As Object, bills As Object, k As Variant, tbl As Variant, fees As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2500, , T("post.err.licence")
    If LenB(Trim$(reason)) = 0 Then Err.Raise vbObjectError + 2517, , T("rcpt.err.reason")
    Set h = Data_GetRecord("tblReceipts", receiptID)
    If h Is Nothing Then Err.Raise vbObjectError + 2518, , T("rcpt.err.notfound")
    If NzNum(h("IsVoid")) <> 0 Then Err.Raise vbObjectError + 2519, , T("post.err.alreadyvoid")
    Post_Reverse NzStr(h("VoucherID")), reason
    Data_Void "tblReceipts", receiptID
    Set loans = NewDict(): Set bills = NewDict(): Set fees = NewDict()
    a = Data_Select("tblReceiptLines", "ReceiptID", receiptID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Data_Void "tblReceiptLines", NzStr(a(i, 1))
            Select Case NzStr(a(i, Data_Col("tblReceiptLines", "LineType")))
                Case "LoanPrincipal", "LoanSC", "Penalty", "LoanSavings": loans(NzStr(a(i, Data_Col("tblReceiptLines", "RefID")))) = 1
                Case "LoanFee": fees(NzStr(a(i, Data_Col("tblReceiptLines", "RefID")))) = 1
                Case "Bill", "LateFee": bills(NzStr(a(i, Data_Col("tblReceiptLines", "RefID")))) = 1
            End Select
        Next i
    End If
    For Each tbl In Array("tblShareTxn", "tblSavingsTxn", "tblPassbooks")
        a = Data_Select(CStr(tbl), "ReceiptID", receiptID)
        If Not IsEmpty(a) Then
            For i = 1 To UBound(a, 1): Data_Void CStr(tbl), NzStr(a(i, 1)): Next i
        End If
    Next tbl
    For Each k In loans.Keys: Loan_Recalc CStr(k): Next k
    For Each k In bills.Keys: Bill_Recalc CStr(k): Next k
    For Each k In fees.Keys: Loan_RecalcFeePaid CStr(k): Next k
    Audit_Log "VOID", "Receipt", receiptID, NzStr(h("ReceiptNo")) & ": " & reason
End Sub

' Passbook issue register row (and the member's current passbook number). Returns PassbookID.
Public Function Pass_Issue(ByVal memberID As String, ByVal d As Date, ByVal fee As Double, ByVal receiptID As String) As String
    Dim p As Object, m As Object
    Set p = NewDict()
    p("MemberID") = memberID: p("PassbookNo") = Seq_NextAuto("DOC.PassbookNo", "PB-", 5): p("IssueDate") = d
    p("Fee") = fee: p("ReceiptID") = receiptID
    Pass_Issue = Data_Add("tblPassbooks", p)
    Set m = NewDict(): m("PassbookNo") = p("PassbookNo")
    Data_Update "tblMembers", memberID, m
End Function

' Suggested dues for the collection screen: Collection of Rcpt_NewLine
' (admission fee if unpaid, compulsory savings arrears, loan instalments due, unpaid bills).
Public Function Rcpt_SuggestDues(ByVal memberID As String, ByVal asOf As Date) As Collection
    Dim c As New Collection, sid As String, arr As Double, a As Variant, i As Long, amt As Double
    If Not Mem_AdmissionPaid(memberID) And Val(Setting_Get("AdmissionFee", "0")) > 0 Then
        c.Add Rcpt_NewLine("AdmissionFee", Val(Setting_Get("AdmissionFee", "0")), memberID)
    End If
    sid = Sav_FindAccount(memberID, "Compulsory")
    If LenB(sid) > 0 Then
        arr = Sav_Arrears(sid, asOf)
        If arr > 0 Then c.Add Rcpt_NewLine("Savings", arr, sid)
    End If
    a = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then
                amt = Loan_DueNow(NzStr(a(i, 1)), asOf)
                If amt > 0 Then c.Add Rcpt_NewLine("Loan", amt, NzStr(a(i, 1)))
            End If
        Next i
    End If
    ' processing fee of an approved loan not yet disbursed (approved within FeeAdvanceDays)
    a = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Approved" Then
                If CDbl(asOf) - NzNum(a(i, Data_Col("tblLoans", "ApproveDate"))) <= Val(Setting_Get("FeeAdvanceDays", "7")) Then
                    amt = Loan_FeeDue(NzStr(a(i, 1)))
                    If amt > 0 Then c.Add Rcpt_NewLine("LoanFee", amt, NzStr(a(i, 1)))
                End If
            End If
        Next i
    End If
    a = Data_Select("tblBills", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount"))) > 0.001 Then
                c.Add Rcpt_NewLine("Bill", Bill_DueWithFee(NzStr(a(i, 1)), asOf), NzStr(a(i, 1)))
            End If
        Next i
    End If
    Set Rcpt_SuggestDues = c
End Function

' Label for a receipt line in the current language.
Public Function Rcpt_LineLabel(ByVal lineType As String, ByVal refID As String) As String
    Dim r As Object
    Rcpt_LineLabel = T("rcpt.lt." & lineType)
    Select Case lineType
        Case "Savings"
            Set r = Data_GetRecord("tblSavingsAcc", refID)
            If Not r Is Nothing Then Rcpt_LineLabel = ListLabel("SavingsProduct", NzStr(r("Product"))) & " (" & NzStr(r("AccountNo")) & ")"
        Case "Loan", "LoanPrincipal", "LoanSC", "Penalty", "LoanSavings", "LoanFee"
            Set r = Data_GetRecord("tblLoans", refID)
            If Not r Is Nothing Then Rcpt_LineLabel = Rcpt_LineLabel & " " & NzStr(r("LoanNo"))
        Case "Bill", "LateFee"
            Set r = Data_GetRecord("tblBills", refID)
            If Not r Is Nothing Then Rcpt_LineLabel = Rcpt_LineLabel & " " & NzStr(r("BillMonth"))
    End Select
End Function
