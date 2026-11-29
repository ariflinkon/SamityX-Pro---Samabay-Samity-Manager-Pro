'===============================================================================
' frmLoanDisburse - committee approval (resolution no.), rejection, disbursement
' (schedule + voucher), reschedule and write-off; prints the loan card.
'===============================================================================
Option Explicit

Private mLoan As String

Private Sub UserForm_Initialize()
    Dim r(0 To 2, 0 To 1) As Variant
    UI_StyleForm Me, "rb.btnLoanDisburse"
    UI_Captions Me, Array("lblShow=loan.show", "lblApHead=loan.aphead", "lblApproved=loan.approved", "lblRes=shr.resolution", _
        "lblApDate=col.date", "btnApprove=loan.approve", "btnReject=loan.reject", "lblDbHead=loan.dbhead", "lblDbDate=loan.dbdate", _
        "lblFirstDue=loan.firstdue", "lblCashAcc=col.cashacc", "btnDisburse=loan.disburse", "lblRsHead=loan.rshead", _
        "lblNewN=loan.n", "lblNewRate=loan.rate", "lblNewFirst=loan.firstdue", "lblRes2=shr.resolution", _
        "btnReschedule=loan.reschedule", "btnWriteOff=loan.writeoff", "btnCard=rptn.loancard")
    lblApHead.Font.Bold = True: lblDbHead.Font.Bold = True: lblRsHead.Font.Bold = True
    r(0, 0) = "Applied": r(0, 1) = ListLabel("LoanStatus", "Applied")
    r(1, 0) = "Approved": r(1, 1) = ListLabel("LoanStatus", "Approved")
    r(2, 0) = "Active": r(2, 1) = ListLabel("LoanStatus", "Active")
    cboShow.ColumnCount = 2: cboShow.BoundColumn = 1: cboShow.TextColumn = 2: cboShow.ColumnWidths = "0 pt;": cboShow.Style = 2
    cboShow.List = r
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtApDate.Text = FmtDate(Date): txtDbDate.Text = FmtDate(Date)
    txtFirstDue.Text = FmtDate(DateAdd("m", 1, Date)): txtNewFirst.Text = FmtDate(DateAdd("m", 1, Date))
    lstLoans.ColumnCount = 6
    lstLoans.ColumnWidths = "0 pt;90 pt;80 pt;290 pt;120 pt;120 pt"
    cboShow.ListIndex = 0
    ' v1.12.0: decision number only when the committee is used (Settings > Rules); picked from a list
    lblRes.Visible = Committee_On(): txtRes.Visible = Committee_On()
    lblRes2.Visible = Committee_On(): txtRes2.Visible = Committee_On()
    If Committee_On() Then Res_FillCombo txtRes: Res_FillCombo txtRes2
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnLoanDisburse")
End Sub

Private Sub cboShow_Change()
    LoadLoans
End Sub

Private Sub LoadLoans()
    Dim a As Variant, i As Long
    lstLoans.Clear: mLoan = "": lblInfo.Caption = ""
    a = Data_Select("tblLoans", "Status", UI_ComboCode(cboShow))
    If IsEmpty(a) Then Exit Sub
    For i = 1 To UBound(a, 1)
        lstLoans.AddItem NzStr(a(i, 1))
        lstLoans.List(lstLoans.ListCount - 1, 1) = NzStr(a(i, Data_Col("tblLoans", "LoanNo")))
        lstLoans.List(lstLoans.ListCount - 1, 2) = Mem_No(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
        lstLoans.List(lstLoans.ListCount - 1, 3) = Mem_Name(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
        lstLoans.List(lstLoans.ListCount - 1, 4) = FmtMoney(NzNum(a(i, Data_Col("tblLoans", IIf(UI_ComboCode(cboShow) = "Applied", "AppliedAmount", "ApprovedAmount")))), False)
        lstLoans.List(lstLoans.ListCount - 1, 5) = FmtDate(a(i, Data_Col("tblLoans", "ApplyDate")))
    Next i
End Sub

Private Sub lstLoans_Click()
    Dim l As Object
    If lstLoans.ListIndex < 0 Then Exit Sub
    mLoan = NzStr(lstLoans.List(lstLoans.ListIndex, 0))
    Set l = Data_GetRecord("tblLoans", mLoan)
    txtApproved.Text = FmtMoney(NzNum(l("AppliedAmount")), False)
    txtNewRate.Text = CStr(NzNum(l("RatePct")))
    lblInfo.Caption = TF("loan.info", NzStr(l("LoanNo")), NzNum(l("RatePct")), ListLabel("LoanMethod", NzStr(l("Method"))), _
        ListLabel("Frequency", NzStr(l("Frequency"))), NzNum(l("Installments")), Loan_GuarantorCount(mLoan), _
        FmtMoney(Loan_OutstandingPrincipal(mLoan)), NzStr(l("Purpose")))
    If NzStr(l("Status")) <> "Active" Then
        txtFirstDue.Text = FmtDate(Loan_FirstDue(Date, NzStr(l("Frequency")), NzStr(l("WeekDay")), CLng(NzNum(l("MonthDay"))), NzStr(l("CollectDays"))))
        lblInfo.Caption = lblInfo.Caption & vbLf & TF("loan.feeinfo", FmtMoney(Loan_FeeTotal(mLoan)), FmtMoney(NzNum(l("FeePaid"))), _
            NzNum(Loan_Product(NzStr(l("ProductID")))("InsuranceFeePct")), ListLabel("RateBasis", Loan_RateBasis(l)))
    End If
    UI_FitWrapLabel lblInfo, UI_FontSize()                  ' three lines: smaller font instead of a cut line
End Sub

Private Sub txtDbDate_AfterUpdate()
    Dim l As Object, v As Variant
    If LenB(mLoan) = 0 Then Exit Sub
    Set l = Data_GetRecord("tblLoans", mLoan)
    v = ParseDate(txtDbDate.Text)
    If IsEmpty(v) Then Exit Sub
    txtFirstDue.Text = FmtDate(Loan_FirstDue(CDate(v), NzStr(l("Frequency")), NzStr(l("WeekDay")), CLng(NzNum(l("MonthDay"))), NzStr(l("CollectDays"))))
End Sub

Private Function Need() As Boolean
    UI_SetError Me, ""
    If LenB(mLoan) = 0 Then UI_SetError Me, T("loan.err.select"): Exit Function
    If Not Lic_RequireWrite() Then Exit Function
    Need = True
End Function

Private Sub btnApprove_Click()
    Dim amt As Double, d As Date
    On Error GoTo EH
    If Not Need() Then Exit Sub
    If Not Sec_Require("LOAN_APPROVE") Then Exit Sub
    If Not UI_GetAmount(Me, txtApproved, amt) Then Exit Sub
    If Not UI_GetDate(Me, txtApDate, d) Then Exit Sub
    If Committee_On() And Not Res_Exists(txtRes.Text) Then
        If Not UI_Confirm(T("loan.warnres")) Then Exit Sub
    End If
    Loan_Approve mLoan, amt, txtRes.Text, d
    LoadLoans
    UI_SetOK Me, T("msg.saved")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnReject_Click()
    On Error GoTo EH
    If Not Need() Then Exit Sub
    If Not Sec_Require("LOAN_APPROVE") Then Exit Sub
    If Not UI_Confirm(T("loan.confirmreject")) Then Exit Sub
    Loan_Reject mLoan, txtRes.Text
    LoadLoans
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnDisburse_Click()
    Dim d As Date, f As Date, id As String
    On Error GoTo EH
    If Not Need() Then Exit Sub
    If Not Sec_Require("LOAN_DISBURSE") Then Exit Sub
    If Not UI_GetDate(Me, txtDbDate, d) Then Exit Sub
    If Not UI_GetDate(Me, txtFirstDue, f) Then Exit Sub
    If Not UI_Confirm(T("loan.confirmdisburse")) Then Exit Sub
    id = mLoan
    Loan_Disburse id, d, f, UI_ComboCode(cboCashAcc)
    Me.Hide
    UI_Defer "R_LoanCard", id
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnReschedule_Click()
    Dim n As Double, rt As Double, f As Date, ok As Boolean, newID As String
    On Error GoTo EH
    If Not Need() Then Exit Sub
    If Not Sec_Require("LOAN_APPROVE") Then Exit Sub
    n = ParseAmount(txtNewN.Text, ok): If Not ok Or n < 1 Then UI_SetError Me, T("set.err.number"): Exit Sub
    rt = ParseAmount(txtNewRate.Text, ok): If Not ok Then UI_SetError Me, T("set.err.number"): Exit Sub
    If Not UI_GetDate(Me, txtNewFirst, f) Then Exit Sub
    If Not UI_Confirm(T("loan.confirmreschedule")) Then Exit Sub
    newID = Loan_Reschedule(mLoan, CLng(n), rt, f, txtRes2.Text, Date)
    Me.Hide
    UI_Defer "R_LoanCard", newID
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnWriteOff_Click()
    Dim vid As String
    On Error GoTo EH
    If Not Need() Then Exit Sub
    If Not Sec_Require("LOAN_APPROVE") Then Exit Sub
    If Not UI_Confirm(TF("loan.confirmwriteoff", FmtMoney(Loan_OutstandingPrincipal(mLoan)))) Then Exit Sub
    vid = Loan_WriteOff(mLoan, txtRes2.Text, Date)
    Me.Hide
    UI_Defer "R_Voucher", vid
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnCard_Click()
    If LenB(mLoan) = 0 Then Exit Sub
    Me.Hide
    UI_Defer "R_LoanCard", mLoan
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
