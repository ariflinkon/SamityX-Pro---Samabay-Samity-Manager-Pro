'===============================================================================
' frmLoanApply - loan application with eligibility check, schedule preview,
' guarantors and references. Approval and disbursement are in frmLoanDisburse.
' v1.9.0: right-hand column with three tabs - guarantor 1 (mandatory), guarantor 2
' (optional, switched on with chkG2) and two references (name, mobile, address).
' The application, its guarantors and references are saved together
' (Loan_ApplyWithParties); nothing is saved without guarantor 1. A member whose
' application is still "Applied" opens it, so its guarantors / references can be
' completed or corrected (btnAddG = Loan_SaveParties). Every address box is free text.
' v1.11.0 easy entry: the first loan product is already chosen (its defaults filled in), and
' "Approve and disburse now" (with the committee resolution no., any text) applies, approves
' and disburses in one click for a user allowed to do all three, then shows the loan card.
' Without the tick the loan waits for Loan > Approve / disburse as before.
'===============================================================================
Option Explicit

Private mMember As String
Private mLoan As String
Private mTab As Long

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnLoanApply"
    UI_Captions Me, Array("lblFind=col.member", "btnFind=frm.search", "lblProduct=loan.product", "lblAmount=col.amount", _
        "lblN=loan.n", "lblApplyDate=col.date", "lblPurpose=loan.purpose", "btnCheck=loan.check", "btnApply=loan.apply", _
        "lblGMember=loan.gmember", "lblGName=loan.gname", "lblGNID=mem.NID", "lblGMobile=mem.Mobile", _
        "lblGRel=mem.NomineeRelation", "lblGAddr=loan.address", "btnAddG=loan.saveparties", _
        "lblG2Member=loan.gmember", "lblG2Name=loan.gname", "lblG2NID=mem.NID", "lblG2Mobile=mem.Mobile", _
        "lblG2Rel=mem.NomineeRelation", "lblG2Addr=loan.address", "chkG2=loan.addg2", _
        "btnTabG1=loan.tab.g1", "btnTabG2=loan.tab.g2", "btnTabRef=loan.tab.refs", _
        "lblR1Head=loan.ref1", "lblR1Name=rpt.name", "lblR1Mobile=mem.Mobile", "lblR1Addr=loan.address", _
        "lblR2Head=loan.ref2", "lblR2Name=rpt.name", "lblR2Mobile=mem.Mobile", "lblR2Addr=loan.address", _
        "lblFreq=fld.Frequency", "lblRateBasis=hdr.RateBasis", "lblLoanType=hdr.LoanType", "lblSavInst=hdr.SavingsPerInst", _
        "lblWeekDay=hdr.WeekDay", "lblMonthDay=hdr.MonthDay", "lblCollectDays=loan.collectdays", _
        "lblProdDetails=hdr.ProductDetails", "lblMortgage=hdr.MortgageDetails")
    lblGHead.Font.Bold = True
    UI_FillCombo cboFreq, "Frequency"
    UI_FillCombo cboRateBasis, "RateBasis"
    UI_FillCombo cboLoanType, "LoanType"
    UI_FillCombo cboWeekDay, "WeekDay"
    Dim c As Variant
    For Each c In Array("Sat", "Sun", "Mon", "Tue", "Wed", "Thu", "Fri")
        Me.Controls("chkD" & c).Caption = ListLabel("WeekDay", CStr(c))
        Me.Controls("chkD" & c).Value = Not Loan_IsOffDay(NextWeekday(CStr(c)))
    Next c
    UI_FillRef cboProduct, "product"
    UI_FillCombo cboGRel, "Relation"
    UI_FillCombo cboG2Rel, "Relation"
    txtApplyDate.Text = FmtDate(Date)
    txtMember.Font.Name = "Segoe UI": txtGMember.Font.Name = "Segoe UI": txtG2Member.Font.Name = "Segoe UI"
    For Each c In Array("txtGMobile", "txtG2Mobile", "txtR1Mobile", "txtR2Mobile", "txtGNID", "txtG2NID")
        Me.Controls(c).Font.Name = "Segoe UI"
    Next c
    For Each c In Array("lblGHead", "lblR1Head", "lblR2Head")
        Me.Controls(c).Font.Bold = True
    Next c
    For Each c In Array("txtGAddr", "txtG2Addr", "txtR1Addr", "txtR2Addr")   ' free text, several lines
        Me.Controls(c).Locked = False: Me.Controls(c).Enabled = True
        Me.Controls(c).MultiLine = True: Me.Controls(c).WordWrap = True: Me.Controls(c).EnterKeyBehavior = True
    Next c
    lblGInfo.ForeColor = CLR_OK: lblG2Info.ForeColor = CLR_OK
    lstG.ColumnCount = 4: lstG.ColumnWidths = "40 pt;100 pt;64 pt;96 pt"
    btnAddG.Enabled = False
    chkG2.Value = False
    EnableG2
    ShowTab 1
    chkApproveNow.Caption = T("easy.approvenow"): lblResNow.Caption = T("shr.resolution")
    ' v2.0.0: without the committee there is nobody to wait for: approve and pay out at once (ticked);
    ' with the committee on, the application waits for its decision (not ticked)
    chkApproveNow.Value = Not Committee_On(): txtResNow.Enabled = chkApproveNow.Value
    If cboProduct.ListCount > 0 And cboProduct.ListIndex < 0 Then cboProduct.ListIndex = 0   ' defaults of the first product
    ' v1.12.0: decision number only when the committee is used (Settings > Rules); picked from a list
    lblResNow.Visible = Committee_On(): txtResNow.Visible = Committee_On()
    If Committee_On() Then Res_FillCombo txtResNow
End Sub

Private Sub chkApproveNow_Click()
    txtResNow.Enabled = chkApproveNow.Value
    If chkApproveNow.Value And txtResNow.Visible Then txtResNow.SetFocus   ' hidden when the committee is off
End Sub

'--- tabs: 1 guarantor 1, 2 guarantor 2, 3 references -------------------------------
Private Function TabControls(ByVal k As Long) As Variant
    Select Case k
        Case 1: TabControls = Array("lblGMember", "txtGMember", "lblGName", "txtGName", "lblGInfo", "lblGNID", "txtGNID", _
                    "lblGMobile", "txtGMobile", "lblGRel", "cboGRel", "lblGAddr", "txtGAddr")
        Case 2: TabControls = Array("chkG2", "lblG2Member", "txtG2Member", "lblG2Name", "txtG2Name", "lblG2Info", "lblG2NID", _
                    "txtG2NID", "lblG2Mobile", "txtG2Mobile", "lblG2Rel", "cboG2Rel", "lblG2Addr", "txtG2Addr")
        Case Else: TabControls = Array("lblR1Head", "lblR1Name", "txtR1Name", "lblR1Mobile", "txtR1Mobile", "lblR1Addr", "txtR1Addr", _
                    "lblR2Head", "lblR2Name", "txtR2Name", "lblR2Mobile", "txtR2Mobile", "lblR2Addr", "txtR2Addr")
    End Select
End Function

Private Sub ShowTab(ByVal k As Long)
    Dim i As Long, c As Variant, b As Variant
    mTab = k
    For i = 1 To 3
        For Each c In TabControls(i)
            Me.Controls(c).Visible = (i = k)
        Next c
    Next i
    For Each b In Array("btnTabG1", "btnTabG2", "btnTabRef")      ' v2.0: the open tab is dark blue
        UI_SetButtonRole Me.Controls(b), "tab"
    Next b
    UI_SetButtonRole Me.Controls(Choose(k, "btnTabG1", "btnTabG2", "btnTabRef")), "tabon"
    lblGHead.Caption = T(Choose(k, "loan.g1head", "loan.g2head", "loan.refhead"))
End Sub

Private Sub btnTabG1_Click()
    ShowTab 1
End Sub

Private Sub btnTabG2_Click()
    ShowTab 2
End Sub

Private Sub btnTabRef_Click()
    ShowTab 3
End Sub

' Guarantor 2 is optional: its boxes open only when "add a second guarantor" is ticked.
Private Sub chkG2_Click()
    EnableG2
End Sub

Private Sub EnableG2()
    Dim c As Variant
    For Each c In Array("txtG2Member", "txtG2Name", "txtG2NID", "txtG2Mobile", "cboG2Rel", "txtG2Addr")
        Me.Controls(c).Enabled = chkG2.Value
        Me.Controls(c).BackColor = IIf(chkG2.Value, RGB(255, 255, 255), RGB(241, 245, 249))
    Next c
End Sub

' A member number typed for a guarantor shows the member's name (or "not found").
Private Sub txtGMember_AfterUpdate()
    ShowMemberInfo txtGMember, lblGInfo
End Sub

Private Sub txtG2Member_AfterUpdate()
    ShowMemberInfo txtG2Member, lblG2Info
End Sub

Private Sub ShowMemberInfo(ByVal tb As Object, ByVal lb As Object)
    Dim gid As String
    lb.Caption = ""
    If LenB(Trim$(tb.Text)) = 0 Then lb.Caption = T("loan.ghint"): lb.ForeColor = CLR_MUTED: Exit Sub
    gid = Mem_Resolve(tb.Text)
    If LenB(gid) = 0 Then
        lb.Caption = T("mem.err.notfound"): lb.ForeColor = CLR_ERR
    Else
        lb.Caption = Mem_No(gid) & "  " & Mem_Name(gid): lb.ForeColor = CLR_OK
    End If
End Sub

' One guarantor block as a Dictionary (Nothing for guarantor 2 when it is not switched on).
' A member number that cannot be found is reported and stops the save.
Private Function ReadGuarantor(ByVal sfx As String, ByRef ok As Boolean) As Object
    Dim g As Object, key As String, gid As String
    ok = True
    If sfx = "G2" And Not chkG2.Value Then Exit Function
    Set g = NewDict()
    key = Trim$(Me.Controls("txt" & sfx & "Member").Text)
    If LenB(key) > 0 Then
        gid = Mem_Resolve(key)
        If LenB(gid) = 0 Then
            UI_SetError Me, T("mem.err.notfound"): ok = False
            ShowTab IIf(sfx = "G", 1, 2)
            Exit Function
        End If
        g("MemberID") = gid
    End If
    g("Name") = Me.Controls("txt" & sfx & "Name").Text
    g("NID") = Me.Controls("txt" & sfx & "NID").Text
    g("Mobile") = Me.Controls("txt" & sfx & "Mobile").Text
    g("Relation") = UI_ComboCode(Me.Controls("cbo" & sfx & "Rel"))
    g("Address") = Me.Controls("txt" & sfx & "Addr").Text
    Set ReadGuarantor = g
End Function

Private Function ReadReference(ByVal k As Long) As Object
    Dim r As Object
    Set r = NewDict()
    r("Name") = Me.Controls("txtR" & k & "Name").Text
    r("Mobile") = Me.Controls("txtR" & k & "Mobile").Text
    r("Address") = Me.Controls("txtR" & k & "Addr").Text
    Set ReadReference = r
End Function

Private Sub ClearParties()
    Dim c As Variant
    For Each c In Array("txtGMember", "txtGName", "txtGNID", "txtGMobile", "txtGAddr", "txtG2Member", "txtG2Name", _
                        "txtG2NID", "txtG2Mobile", "txtG2Addr", "txtR1Name", "txtR1Mobile", "txtR1Addr", _
                        "txtR2Name", "txtR2Mobile", "txtR2Addr")
        Me.Controls(c).Text = ""
    Next c
    cboGRel.ListIndex = -1: cboG2Rel.ListIndex = -1
    lblGInfo.Caption = "": lblG2Info.Caption = ""
    chkG2.Value = False: EnableG2
    lstG.Clear
End Sub

' Fills the tabs from a saved application (to complete or correct it).
Private Sub LoadParties(ByVal loanID As String)
    Dim p As Object, g As Object, k As Long, sfx As String, r As Object
    ClearParties
    Set p = Loan_Parties(loanID)
    For k = 1 To 2
        sfx = IIf(k = 1, "G", "G2")
        If p.Exists("G" & k) Then
            Set g = p("G" & k)
            If k = 2 Then chkG2.Value = True: EnableG2
            If LenB(NzStr(g("MemberID"))) > 0 Then Me.Controls("txt" & sfx & "Member").Text = Mem_No(NzStr(g("MemberID")))
            Me.Controls("txt" & sfx & "Name").Text = NzStr(g("Name"))
            Me.Controls("txt" & sfx & "NID").Text = NzStr(g("NID"))
            Me.Controls("txt" & sfx & "Mobile").Text = NzStr(g("Mobile"))
            UI_SetComboCode Me.Controls("cbo" & sfx & "Rel"), NzStr(g("Relation"))
            Me.Controls("txt" & sfx & "Addr").Text = NzStr(g("Address"))
        End If
    Next k
    For k = 1 To 2
        If p.Exists("R" & k) Then
            Set r = p("R" & k)
            Me.Controls("txtR" & k & "Name").Text = NzStr(r("Name"))
            Me.Controls("txtR" & k & "Mobile").Text = NzStr(r("Mobile"))
            Me.Controls("txtR" & k & "Addr").Text = NzStr(r("Address"))
        End If
    Next k
    ShowMemberInfo txtGMember, lblGInfo: ShowMemberInfo txtG2Member, lblG2Info
    ListParties loanID
End Sub

' Saved guarantors and references of the application, one line each.
Private Sub ListParties(ByVal loanID As String)
    Dim p As Object, k As Variant, d As Object
    lstG.Clear
    Set p = Loan_Parties(loanID)
    For Each k In Array("G1", "G2", "R1", "R2")
        If p.Exists(k) Then
            Set d = p(k)
            lstG.AddItem T("loan.short." & Left$(k, 1)) & " " & Mid$(k, 2)
            If Left$(k, 1) = "G" Then
                lstG.List(lstG.ListCount - 1, 1) = Loan_PartyName(d)
            Else
                lstG.List(lstG.ListCount - 1, 1) = NzStr(d("Name"))
            End If
            lstG.List(lstG.ListCount - 1, 2) = NzStr(d("Mobile"))
            lstG.List(lstG.ListCount - 1, 3) = Replace(Replace(NzStr(d("Address")), vbCr, " "), vbLf, " ")
        End If
    Next k
End Sub

' An application of this member that is still waiting ("Applied"), or "".
Private Function OpenApplication(ByVal memberID As String) As String
    Dim a As Variant, i As Long
    a = Data_Select("tblLoans", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = UBound(a, 1) To 1 Step -1
        If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Applied" Then OpenApplication = NzStr(a(i, 1)): Exit Function
    Next i
End Function

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnLoanApply")
    ShowTab IIf(mTab = 0, 1, mTab)                  ' the theme repaints buttons: mark the open tab again
    EnableG2
End Sub

' A date with this weekday code (to test the off-day setting).
Private Function NextWeekday(ByVal code As String) As Date
    Dim d As Date
    d = Date
    Do While Loan_WeekdayCode(d) <> code
        d = d + 1
    Loop
    NextWeekday = d
End Function

' Product chosen: its frequency, rate basis, loan type and savings per instalment become the defaults.
Private Sub cboProduct_Change()
    Dim p As Object
    If LenB(UI_ComboCode(cboProduct)) = 0 Then Exit Sub
    Set p = Loan_Product(UI_ComboCode(cboProduct))
    If p Is Nothing Then Exit Sub
    UI_SetComboCode cboFreq, NzStr(p("Frequency"))
    UI_SetComboCode cboRateBasis, IIf(LenB(NzStr(p("RateBasis"))) = 0, "Annual", NzStr(p("RateBasis")))
    UI_SetComboCode cboLoanType, IIf(LenB(NzStr(p("LoanType"))) = 0, "Cash", NzStr(p("LoanType")))
    txtSavInst.Text = CStr(NzNum(p("SavingsPerInst")))
    FreqChanged
End Sub

Private Sub cboFreq_Change()
    FreqChanged
End Sub

Private Sub FreqChanged()
    Dim f As String, c As Variant
    f = UI_ComboCode(cboFreq)
    cboWeekDay.Enabled = (f = "Weekly"): txtMonthDay.Enabled = (f = "Monthly")
    For Each c In Array("Sat", "Sun", "Mon", "Tue", "Wed", "Thu", "Fri")
        Me.Controls("chkD" & c).Enabled = (f = "Daily")
    Next c
End Sub

Private Function CollectDays() As String
    Dim c As Variant
    For Each c In Array("Sat", "Sun", "Mon", "Tue", "Wed", "Thu", "Fri")
        If Me.Controls("chkD" & c).Value Then CollectDays = CollectDays & IIf(LenB(CollectDays) > 0, ",", "") & c
    Next c
End Function

' Options for Loan_Apply from the screen.
Private Function Options() As Object
    Dim o As Object, ok As Boolean, x As Double
    Set o = NewDict()
    o("Frequency") = UI_ComboCode(cboFreq): o("RateBasis") = UI_ComboCode(cboRateBasis)
    o("LoanType") = UI_ComboCode(cboLoanType)
    x = ParseAmount(txtSavInst.Text, ok): If ok Then o("SavingsPerInst") = x
    If o("Frequency") = "Weekly" Then o("WeekDay") = UI_ComboCode(cboWeekDay)
    If o("Frequency") = "Monthly" Then
        x = ParseAmount(txtMonthDay.Text, ok)
        If ok And x >= 1 And x <= 31 Then o("MonthDay") = CLng(x)
    End If
    If o("Frequency") = "Daily" Then o("CollectDays") = CollectDays()
    o("ProductDetails") = txtProdDetails.Text: o("MortgageDetails") = txtMortgage.Text
    Set Options = o
End Function

Private Sub btnFind_Click()
    mMember = Frm_FindMember(Me)
    mLoan = "": ClearParties: btnApply.Enabled = True: btnAddG.Enabled = False
    If LenB(mMember) = 0 Then Exit Sub
    mLoan = OpenApplication(mMember)
    If LenB(mLoan) > 0 Then                         ' waiting application: complete / correct its parties
        LoadParties mLoan
        btnApply.Enabled = False: btnAddG.Enabled = True
        UI_SetOK Me, TF("loan.openapp", NzStr(Data_GetRecord("tblLoans", mLoan)("LoanNo")))
        ShowTab 1
    End If
End Sub

Private Function ReadInputs(ByRef amt As Double, ByRef n As Long, ByRef d As Date) As Boolean
    Dim ok As Boolean, x As Double
    UI_SetError Me, ""
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Function
    If LenB(UI_ComboCode(cboProduct)) = 0 Then UI_SetError Me, T("loan.err.product"): Exit Function
    If Not UI_GetAmount(Me, txtAmount, amt) Then Exit Function
    x = ParseAmount(txtN.Text, ok)
    If Not ok Or x < 1 Or x <> Int(x) Then UI_SetError Me, T("set.err.number"): txtN.SetFocus: Exit Function
    n = CLng(x)
    If Not UI_GetDate(Me, txtApplyDate, d) Then Exit Function
    ReadInputs = True
End Function

' v2.0.0: the result is shown in full in a message window (it has up to six lines; on the form it was
' cut off) and in one short line at the bottom of the form.
Private Sub btnCheck_Click()
    Dim amt As Double, n As Long, d As Date, msg As String, p As Object, s As Variant, tot As Double, k As Long
    If Not ReadInputs(amt, n, d) Then Exit Sub
    msg = Loan_Eligibility(mMember, UI_ComboCode(cboProduct), amt, n)
    Set p = Loan_Product(UI_ComboCode(cboProduct))
    Dim o As Object
    Set o = Options()
    s = Loan_BuildSchedule(amt, NzNum(p("RatePct")), n, NzStr(p("Method")), NzStr(o("Frequency")), _
            Loan_FirstDue(d, NzStr(o("Frequency")), NzStr(o("WeekDay")), CLng(NzNum(o("MonthDay"))), NzStr(o("CollectDays"))), _
            NzStr(o("RateBasis")), NzStr(o("CollectDays")), NzNum(o("SavingsPerInst")))
    lblCheck.Caption = IIf(LenB(msg) = 0, T("loan.eligible"), msg)
    If Not IsEmpty(s) Then
        ' v1.12.0: the calculation in plain words: principal + service charge per instalment, totals,
        ' and the savings deposit collected with each instalment shown apart (it is not loan repayment)
        For k = 1 To UBound(s, 1): tot = tot + s(k, 3) + s(k, 4): Next k
        lblCheck.Caption = lblCheck.Caption & vbLf & _
            TF("loan.calc1", FmtMoney(amt, False, 0), n, FmtMoney(s(1, 3)), FmtMoney(s(1, 4)), FmtMoney(s(1, 3) + s(1, 4))) & vbLf & _
            TF("loan.calc2", FmtMoney(tot - amt), NzNum(p("RatePct")), FmtMoney(tot), Loan_GuarantorsNeeded(UI_ComboCode(cboProduct)))
        If s(1, 5) > 0 Then lblCheck.Caption = lblCheck.Caption & vbLf & _
            TF("loan.calcsav", FmtMoney(s(1, 5)), FmtMoney(s(1, 3) + s(1, 4) + s(1, 5)))
    End If
    If LenB(msg) = 0 Then
        If IsEmpty(s) Then
            UI_SetOK Me, T("loan.eligible")
        Else
            UI_SetOK Me, T("loan.eligible") & "  " & TF("loan.checkshort", FmtMoney(s(1, 3) + s(1, 4) + s(1, 5)), FmtMoney(tot))
        End If
        UI_Msg lblCheck.Caption, MSG_INFO, "OK", T("loan.checktitle")
    Else
        UI_SetError Me, msg
        UI_Msg lblCheck.Caption, MSG_WARN, "OK", T("loan.checktitle")
    End If
End Sub

Private Sub btnApply_Click()
    Dim amt As Double, n As Long, d As Date, g1 As Object, g2 As Object, ok As Boolean, msg As String, where As Long
    On Error GoTo EH
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("LOAN_APPLY") Then Exit Sub
    If Not ReadInputs(amt, n, d) Then Exit Sub
    Set g1 = ReadGuarantor("G", ok): If Not ok Then Exit Sub
    Set g2 = ReadGuarantor("G2", ok): If Not ok Then Exit Sub
    msg = Loan_CheckParties(mMember, UI_ComboCode(cboProduct), g1, g2, ReadReference(1), ReadReference(2), where)
    If LenB(msg) > 0 Then UI_SetError Me, msg: ShowTab where: Exit Sub
    If chkApproveNow.Value And Committee_On() And LenB(Trim$(txtResNow.Text)) = 0 Then     ' asked before saving, not after
        If Sec_Can("LOAN_APPROVE") Then UI_SetError Me, T("easy.err.resnow"): txtResNow.SetFocus: Exit Sub
    End If
    mLoan = Loan_ApplyWithParties(mMember, UI_ComboCode(cboProduct), amt, n, txtPurpose.Text, d, Options(), _
                                  g1, g2, ReadReference(1), ReadReference(2))
    btnApply.Enabled = False: btnAddG.Enabled = True
    ListParties mLoan
    UI_SetOK Me, TF(IIf(Committee_On(), "loan.applied", "loan.applied2"), NzStr(Data_GetRecord("tblLoans", mLoan)("LoanNo")))
    If chkApproveNow.Value Then ApproveAndDisburse amt, d
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' Same click: committee approval (applied amount, resolution no.) and disbursement in cash on the
' application date; the first instalment date follows the loan's schedule settings.
Private Sub ApproveAndDisburse(ByVal amt As Double, ByVal d As Date)
    Dim l As Object, firstDue As Date, id As String
    On Error GoTo EH
    If Committee_On() And LenB(Trim$(txtResNow.Text)) = 0 Then UI_SetError Me, T("easy.err.resnow"): txtResNow.SetFocus: Exit Sub
    If Not Sec_Can("LOAN_APPROVE") Or Not Sec_Can("LOAN_DISBURSE") Then UI_SetError Me, T("easy.err.rightsnow"): Exit Sub
    Set l = Data_GetRecord("tblLoans", mLoan)
    If Not UI_Confirm(TF("easy.confirmnow", NzStr(l("LoanNo")), FmtMoney(amt))) Then Exit Sub
    id = mLoan
    Loan_Approve id, amt, Trim$(txtResNow.Text), d
    Set l = Data_GetRecord("tblLoans", id)
    firstDue = Loan_FirstDue(d, NzStr(l("Frequency")), NzStr(l("WeekDay")), CLng(NzNum(l("MonthDay"))), NzStr(l("CollectDays")))
    Loan_Disburse id, d, firstDue, Acc_For("CASH")
    Me.Hide
    UI_Defer "R_LoanCard", id
    Exit Sub
EH:
    UI_SetError Me, TF("easy.err.nownot", NzStr(Data_GetRecord("tblLoans", mLoan)("LoanNo"))) & " " & Err.Description
End Sub

' Saves the guarantors / references of the open application (still "Applied").
Private Sub btnAddG_Click()
    Dim g1 As Object, g2 As Object, ok As Boolean, msg As String, where As Long
    On Error GoTo EH
    If LenB(mLoan) = 0 Then Exit Sub
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("LOAN_APPLY") Then Exit Sub
    Set g1 = ReadGuarantor("G", ok): If Not ok Then Exit Sub
    Set g2 = ReadGuarantor("G2", ok): If Not ok Then Exit Sub
    msg = Loan_CheckParties(mMember, NzStr(Data_GetRecord("tblLoans", mLoan)("ProductID")), g1, g2, _
                            ReadReference(1), ReadReference(2), where)
    If LenB(msg) > 0 Then UI_SetError Me, msg: ShowTab where: Exit Sub
    Loan_SaveParties mLoan, g1, g2, ReadReference(1), ReadReference(2)
    ListParties mLoan
    UI_SetOK Me, T("msg.saved")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
