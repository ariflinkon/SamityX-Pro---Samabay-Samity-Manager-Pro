Attribute VB_Name = "modPayroll"
'===============================================================================
' modPayroll - staff records and monthly salary. A salary sheet is prepared once
' per month (never twice for the same staff + month); paying posts a payment
' voucher Dr 5101 salaries / Cr cash-bank (net), deductions to 4199 other income.
'===============================================================================
Option Explicit

Public Function Staff_Save(ByVal rec As Object, Optional ByVal staffID As String = "") As String
    Dim ch As String, s As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2800, , T("post.err.licence")
    If LenB(Trim$(NzStr(rec("NameBn")))) = 0 Then Err.Raise vbObjectError + 2801, , T("mem.err.name")
    s = Mem_NormalizeMobile(NzStr(rec("Mobile")))
    If LenB(s) > 0 And Not Mem_MobileOK(s) Then Err.Raise vbObjectError + 2802, , T("mem.err.mobile")
    rec("Mobile") = s
    If NzNum(rec("BasicSalary")) < 0 Or NzNum(rec("Allowance")) < 0 Then Err.Raise vbObjectError + 2803, , T("set.err.number")
    If LenB(NzStr(rec("Status"))) = 0 Then rec("Status") = "Active"
    If LenB(staffID) = 0 Then
        staffID = Data_Add("tblStaff", rec)
        Audit_Log "CREATE", "Staff", staffID, NzStr(rec("NameBn"))
    Else
        ch = Data_Update("tblStaff", staffID, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "Staff", staffID, ch
    End If
    Staff_Save = staffID
End Function

' Prepares salary rows for all active staff for a month (YYYY-MM). Returns rows created.
Public Function Pay_Prepare(ByVal payMonth As String) As Long
    Dim st As Variant, have As Object, a As Variant, i As Long, recs As New Collection, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2800, , T("post.err.licence")
    If Not Bill_ValidMonth(payMonth) Then Err.Raise vbObjectError + 2804, , T("bill.err.month")
    Set have = NewDict()
    a = Data_Select("tblSalary", "PayMonth", payMonth)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1): have(NzStr(a(i, Data_Col("tblSalary", "StaffID")))) = 1: Next i
    End If
    st = Data_Select("tblStaff", "Status", "Active")
    If IsEmpty(st) Then Exit Function
    For i = 1 To UBound(st, 1)
        If Not have.Exists(NzStr(st(i, 1))) Then
            Set d = NewDict()
            d("PayMonth") = payMonth: d("StaffID") = NzStr(st(i, 1))
            d("Basic") = NzNum(st(i, Data_Col("tblStaff", "BasicSalary")))
            d("Allowance") = NzNum(st(i, Data_Col("tblStaff", "Allowance")))
            d("Deduction") = 0
            d("NetPay") = d("Basic") + d("Allowance")
            recs.Add d
        End If
    Next i
    If recs.Count > 0 Then Data_AddMany "tblSalary", recs
    Audit_Log "CREATE", "Salary", payMonth, recs.Count & " rows"
    Pay_Prepare = recs.Count
End Function

' deduction = other deductions (income); advanceDeduct = recovery of a salary advance (v1.8.0).
Public Function Pay_Pay(ByVal payID As String, ByVal payDate As Date, ByVal deduction As Double, _
                        ByVal cashAccount As String, Optional ByVal advanceDeduct As Double = 0) As String
    Dim r As Object, gross As Double, net As Double, lines As Collection, vid As String, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2800, , T("post.err.licence")
    Set r = Data_GetRecord("tblSalary", payID)
    If r Is Nothing Then Err.Raise vbObjectError + 2805, , T("pay.err.notfound")
    If LenB(NzStr(r("VoucherID"))) > 0 Then Err.Raise vbObjectError + 2806, , T("pay.err.paid")
    If Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    gross = RoundHalfUp(NzNum(r("Basic")) + NzNum(r("Allowance")), 2)
    deduction = RoundHalfUp(deduction, 2)
    advanceDeduct = RoundHalfUp(advanceDeduct, 2)
    If deduction < 0 Or advanceDeduct < 0 Or deduction + advanceDeduct > gross Then Err.Raise vbObjectError + 2807, , T("set.err.number")
    If advanceDeduct > Adv_Balance(NzStr(r("StaffID")), payDate) + 0.001 Then
        Err.Raise vbObjectError + 2808, , TF("pay.err.advance", FmtMoney(Adv_Balance(NzStr(r("StaffID")), payDate)))
    End If
    net = gross - deduction - advanceDeduct
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("SALARY_EXP"), gross, 0, "", "Staff", NzStr(r("StaffID"))
    If net > 0 Then Post_AddLine lines, cashAccount, 0, net
    If deduction > 0 Then Post_AddLine lines, Acc_For("OTHER_INCOME"), 0, deduction, "", "Staff", NzStr(r("StaffID"))
    If advanceDeduct > 0 Then Post_AddLine lines, Acc_For("SALARY_ADVANCE"), 0, advanceDeduct, "", "Staff", NzStr(r("StaffID"))
    vid = Post_Voucher(VT_PAYMENT, payDate, TF("pay.narr", NzStr(r("PayMonth")), Staff_Name(NzStr(r("StaffID")))), _
                       "Payroll", payID, lines)
    Set d = NewDict()
    d("Deduction") = deduction: d("NetPay") = net: d("PaidDate") = payDate: d("VoucherID") = vid
    d("AdvanceDeduct") = advanceDeduct
    Data_Update "tblSalary", payID, d
    Pay_Pay = vid
End Function

'--- Salary advances (v1.8.0) ----------------------------------------------------------------
' Advance paid: Dr salary advances (sub-ledger Staff) / Cr cash. Recovered through Pay_Pay.
Public Function Adv_Post(ByVal rec As Object) As String
    Dim amt As Double, cashAcc As String, lines As Collection, vid As String, id As String, avail As Currency
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2800, , T("post.err.licence")
    If Data_GetRecord("tblStaff", NzStr(rec("StaffID"))) Is Nothing Then Err.Raise vbObjectError + 2809, , T("pay.err.staff")
    amt = RoundHalfUp(NzNum(rec("Amount")), 2)
    If amt <= 0 Then Err.Raise vbObjectError + 2810, , T("rcpt.err.amount")
    If Not IsDateValue(rec("AdvDate")) Then Err.Raise vbObjectError + 2811, , T("post.err.date")
    cashAcc = NzStr(rec("CashAccount"))
    If LenB(cashAcc) = 0 Then cashAcc = Acc_For("CASH")
    If Not Acc_IsCashBank(cashAcc) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    avail = Acc_Balance(cashAcc, CDate(rec("AdvDate")))
    If CCur(amt) > avail Then Err.Raise vbObjectError + 2812, , TF("ptn.err.cash", FmtMoney(avail))
    id = Data_NextID("tblStaffAdvance")
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("SALARY_ADVANCE"), amt, 0, "", "Staff", NzStr(rec("StaffID"))
    Post_AddLine lines, cashAcc, 0, amt
    vid = Post_Voucher(VT_PAYMENT, CDate(rec("AdvDate")), TF("pay.narr.advance", Staff_Name(NzStr(rec("StaffID")))), "Payroll", id, lines)
    rec("AdvID") = id: rec("Amount") = amt: rec("CashAccount") = cashAcc: rec("VoucherID") = vid
    Data_Add "tblStaffAdvance", rec
    Audit_Log "CREATE", "StaffAdvance", id, NzStr(rec("StaffID")) & " " & amt
    Adv_Post = id
End Function

Public Sub Adv_Void(ByVal advID As String)
    Dim r As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2800, , T("post.err.licence")
    Set r = Data_GetRecord("tblStaffAdvance", advID)
    If r Is Nothing Then Exit Sub
    If NzNum(r("IsVoid")) <> 0 Then Err.Raise vbObjectError + 2813, , T("post.err.alreadyvoid")
    Post_Reverse NzStr(r("VoucherID")), T("pay.advvoid")
    Data_Void "tblStaffAdvance", advID
    Audit_Log "VOID", "StaffAdvance", advID
End Sub

' Advance still to recover from a staff member (ledger: debit - credit on SALARY_ADVANCE for the staff).
Public Function Adv_Balance(ByVal staffID As String, ByVal asOf As Date) As Double
    Dim a As Variant, i As Long, acc As String, cA As Long, cT As Long, cS As Long, cD As Long
    acc = Acc_For("SALARY_ADVANCE")
    a = Data_GetAll("tblVoucherLines")
    If IsEmpty(a) Then Exit Function
    cA = Data_Col("tblVoucherLines", "AccountCode"): cT = Data_Col("tblVoucherLines", "SubLedgerType")
    cS = Data_Col("tblVoucherLines", "SubLedgerID"): cD = Data_Col("tblVoucherLines", "VoucherDate")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cA)) = acc And NzStr(a(i, cT)) = "Staff" And NzStr(a(i, cS)) = staffID And NzNum(a(i, cD)) <= CDbl(asOf) Then
            Adv_Balance = Adv_Balance + NzNum(a(i, Data_Col("tblVoucherLines", "Debit"))) - NzNum(a(i, Data_Col("tblVoucherLines", "Credit")))
        End If
    Next i
    Adv_Balance = RoundHalfUp(Adv_Balance, 2)
End Function

Public Function Staff_Name(ByVal staffID As String) As String
    Dim r As Object
    Set r = Data_GetRecord("tblStaff", staffID)
    If r Is Nothing Then Exit Function
    If Lang_Current() = "en" And LenB(NzStr(r("NameEn"))) > 0 Then Staff_Name = NzStr(r("NameEn")) Else Staff_Name = NzStr(r("NameBn"))
End Function

' 0-based list (StaffID, "name - designation") of active staff, optionally collectors only
Public Function Staff_List(Optional ByVal collectorsOnly As Boolean = False) As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant
    a = Data_Select("tblStaff", "Status", "Active")
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 1)
    For i = 1 To UBound(a, 1)
        If Not collectorsOnly Or NzNum(a(i, Data_Col("tblStaff", "IsCollector"))) <> 0 Then
            r(n, 0) = NzStr(a(i, 1))
            r(n, 1) = Staff_Name(NzStr(a(i, 1))) & " - " & NzStr(a(i, Data_Col("tblStaff", "Designation")))
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant
    ReDim o(0 To n - 1, 0 To 1)
    For i = 0 To n - 1: o(i, 0) = r(i, 0): o(i, 1) = r(i, 1): Next i
    Staff_List = o
End Function
