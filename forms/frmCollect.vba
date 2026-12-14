'===============================================================================
' frmCollect - one member, all dues, one receipt (and one voucher).
' Suggested dues: admission fee, compulsory savings arrears, loan instalments due,
' unpaid bills. Lines can be added/removed before saving. Prints the money receipt:
' the form closes first, then the receipt is shown and the print preview offered (UI_Defer),
' so the receipt sheet and Excel's print preview are never blocked by this form.
' v1.11.0 easy entry: click a line to change its amount (Add becomes Change), pick a type /
' account and the due amount fills in by itself, and money for a member without a voluntary
' savings account goes to "New voluntary savings" - the account is opened with the receipt.
' v2.1.0: a field officer's collection (Settings > FieldEntryApproval) is not posted: it is checked
' and kept for the Admin's approval (modFieldApproval); no receipt is printed until it is approved.
'===============================================================================
Option Explicit

Private Const NEW_VOL As String = "NEW:Voluntary"
Private mMember As String
Private mEdit As Long                  ' line being changed (-1 = adding a new line)
Private mPayoff As Boolean             ' v2.0.0: opened from Loans > "Pay off and close a loan"

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnCollect"
    UI_Captions Me, Array("lblFind=col.member", "btnFind=frm.search", "lblLineType=col.linetype", "lblLineRef=col.lineref", _
        "lblQty=col.qty", "lblAmount=col.amount", "btnAddLine=col.add", "btnRemove=col.remove", "btnDues=col.dues", _
        "lblDate=col.date", "lblPayMode=col.paymode", "lblCashAcc=col.cashacc", "lblTrxRef=col.trxref", "lblNote=col.note", _
        "btnSave=col.save", "btnPayoff=loan.payoffbtn")
    lblKind.Caption = "": lblKind.ForeColor = CLR_NAVY: lblKind.Font.Bold = True: lblKind.WordWrap = True
    lstLines.ColumnCount = 5
    lstLines.ColumnWidths = "0 pt;0 pt;0 pt;700 pt;200 pt"
    cboLineType.ColumnCount = 2: cboLineType.BoundColumn = 1: cboLineType.TextColumn = 2
    cboLineType.ColumnWidths = "0 pt;": cboLineType.Style = 2
    cboLineType.List = LineTypes()
    UI_FillCombo cboPayMode, "PayMode"
    UI_SetComboCode cboPayMode, "Cash"
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    txtMember.Font.Name = "Segoe UI": txtDate.Font.Name = "Segoe UI"
    mEdit = -1
    UpdateTotal
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnCollect")
End Sub

' v2.0.0: Loans > "Pay off and close a loan": find the member, the whole amount still owed comes in
' as one line; the loan closes by itself when the receipt is saved.
Public Sub PayoffMode()
    mPayoff = True
    UI_SetBannerTitle Me, T("rb.btnLoanClose"), T("loan.payoffsub")
End Sub

' The whole amount still owed on a loan of this member (the one picked below, else the only one).
Private Sub btnPayoff_Click()
    Dim a As Variant, lid As String, amt As Double, d As Variant, i As Long
    UI_SetError Me, ""
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): txtMember.SetFocus: Exit Sub
    a = Loan_MemberLoans(mMember, Date)
    If IsEmpty(a) Then UI_SetError Me, T("loan.err.noactive"): Exit Sub
    If UI_ComboCode(cboLineType) = "Loan" And cboLineRef.ListIndex >= 0 Then lid = UI_ComboCode(cboLineRef)
    If LenB(lid) = 0 And UBound(a, 1) = 0 Then lid = CStr(a(0, 0))
    If LenB(lid) = 0 Then                                 ' several loans: pick one first
        UI_SetComboCode cboLineType, "Loan"
        UI_SetError Me, T("loan.err.pickloan")
        Exit Sub
    End If
    d = ParseDate(txtDate.Text): If IsEmpty(d) Then d = Date
    amt = Loan_PayoffAmount(lid, CDate(d))
    If amt <= 0 Then UI_SetError Me, T("loan.err.noactive"): Exit Sub
    For i = lstLines.ListCount - 1 To 0 Step -1           ' one line for this loan: the whole amount
        If CStr(lstLines.List(i, 0)) = "Loan" And CStr(lstLines.List(i, 1)) = lid Then lstLines.RemoveItem i
    Next i
    AddLine "Loan", lid, 0, amt
    EndEdit
    UpdateTotal
    UI_SetOK Me, TF("loan.payoffinfo", NzStr(Data_GetRecord("tblLoans", lid)("LoanNo")), FmtMoney(amt))
End Sub

Public Sub Preset(ByVal memberID As String)
    If LenB(memberID) = 0 Then Exit Sub
    txtMember.Text = Mem_No(memberID)
    btnFind_Click
End Sub

Private Function LineTypes() As Variant
    Dim r(0 To 8, 0 To 1) As Variant, k As Variant, i As Long
    For Each k In Array("Savings", "Loan", "LoanFee", "Share", "AdmissionFee", "FormFee", "PassbookFee", "Bill", "Other")
        r(i, 0) = k: r(i, 1) = T("rcpt.lt." & k): i = i + 1
    Next k
    LineTypes = r
End Function

Private Sub btnFind_Click()
    Dim c As Collection, ln As Object
    mMember = Frm_FindMember(Me)
    lstLines.Clear: EndEdit
    If LenB(mMember) = 0 Then UpdateTotal: Exit Sub
    Set c = Rcpt_SuggestDues(mMember, CDate(IIf(IsEmpty(ParseDate(txtDate.Text)), Date, ParseDate(txtDate.Text))))
    For Each ln In c
        If Not (mPayoff And ln("LineType") <> "Loan") Then AddLine ln("LineType"), NzStr(ln("RefID")), 0, ln("Amount")
    Next ln
    UpdateTotal
    If mPayoff Then btnPayoff_Click
End Sub

Private Sub btnDues_Click()
    btnFind_Click
End Sub

Private Sub AddLine(ByVal lt As String, ByVal refID As String, ByVal qty As Long, ByVal amt As Double)
    Dim lbl As String
    lbl = Rcpt_LineLabel(lt, refID)
    If refID = NEW_VOL Then lbl = T("easy.newvol")
    If lt = "Share" Then lbl = lbl & " x " & qty
    If lt = "Other" Then lbl = lbl & " - " & Acc_Name(refID)
    lstLines.AddItem lt
    lstLines.List(lstLines.ListCount - 1, 1) = refID
    lstLines.List(lstLines.ListCount - 1, 2) = qty
    lstLines.List(lstLines.ListCount - 1, 3) = lbl
    lstLines.List(lstLines.ListCount - 1, 4) = FmtMoney(amt, False)
End Sub

Private Sub cboLineType_Change()
    Dim lt As String, a As Variant, i As Long, r() As Variant
    lt = UI_ComboCode(cboLineType)
    cboLineRef.Clear
    cboLineRef.ColumnCount = 2: cboLineRef.BoundColumn = 1: cboLineRef.TextColumn = 2
    cboLineRef.ColumnWidths = "0 pt;": cboLineRef.Style = 2
    txtQty.Enabled = (lt = "Share")
    Select Case lt
        Case "Savings": a = Sav_Accounts(mMember, True)
            If Not IsEmpty(a) Then
                ReDim r(0 To UBound(a, 1), 0 To 1)
                For i = 0 To UBound(a, 1): r(i, 0) = a(i, 0): r(i, 1) = a(i, 2) & " " & a(i, 1): Next i
                cboLineRef.List = r
            End If
            If LenB(Sav_FindAccount(mMember, "Voluntary")) = 0 Then   ' no voluntary account yet: open it with the receipt
                cboLineRef.AddItem NEW_VOL
                cboLineRef.List(cboLineRef.ListCount - 1, 1) = T("easy.newvol")
            End If
        Case "Loan": a = Loan_MemberLoans(mMember, Date)
            If Not IsEmpty(a) Then
                ReDim r(0 To UBound(a, 1), 0 To 1)
                For i = 0 To UBound(a, 1): r(i, 0) = a(i, 0): r(i, 1) = a(i, 1) & " (" & a(i, 3) & ")": Next i
                cboLineRef.List = r
            End If
        Case "Bill"
            a = Data_Select("tblBills", "MemberID", mMember)
            If Not IsEmpty(a) Then
                For i = 1 To UBound(a, 1)
                    If NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount"))) > 0.001 Then
                        cboLineRef.AddItem NzStr(a(i, 1))
                        cboLineRef.List(cboLineRef.ListCount - 1, 1) = Rcpt_LineLabel("Bill", NzStr(a(i, 1))) & " " & _
                            FmtMoney(Bill_DueWithFee(NzStr(a(i, 1)), Date), False)
                    End If
                Next i
            End If
        Case "LoanFee"                                   ' processing fee of an applied / approved loan
            a = Data_Select("tblLoans", "MemberID", mMember)
            If Not IsEmpty(a) Then
                For i = 1 To UBound(a, 1)
                    Select Case NzStr(a(i, Data_Col("tblLoans", "Status")))
                        Case "Applied", "Approved"
                            If Loan_FeeDue(NzStr(a(i, 1))) > 0 Then
                                cboLineRef.AddItem NzStr(a(i, 1))
                                cboLineRef.List(cboLineRef.ListCount - 1, 1) = NzStr(a(i, Data_Col("tblLoans", "LoanNo"))) & " " & _
                                    FmtMoney(Loan_FeeDue(NzStr(a(i, 1))), False)
                            End If
                    End Select
                Next i
            End If
            If cboLineRef.ListCount > 0 Then txtAmount.Text = FmtMoney(Loan_FeeDue(NzStr(cboLineRef.List(0, 0))), False)
        Case "Other": UI_FillRef cboLineRef, "incomeacc"
        Case "Share": txtQty.Text = "1": txtAmount.Text = FmtMoney(Shr_FaceValue(), False)
        Case "AdmissionFee": txtAmount.Text = Setting_Get("AdmissionFee", "0")
        Case "FormFee": txtAmount.Text = Setting_Get("FormFee", "0")
        Case "PassbookFee": txtAmount.Text = Setting_Get("PassbookFee", "0")
    End Select
    If cboLineRef.ListCount > 0 Then cboLineRef.ListIndex = 0
End Sub

' Picking an account / loan / bill fills in what is due on it (still editable).
Private Sub cboLineRef_Change()
    Dim ref As String, amt As Double, d As Variant, acc As Object
    If cboLineRef.ListIndex < 0 Or mEdit >= 0 Then Exit Sub
    ref = UI_ComboCode(cboLineRef)
    d = ParseDate(txtDate.Text): If IsEmpty(d) Then d = Date
    Select Case UI_ComboCode(cboLineType)
        Case "Savings"
            If ref = NEW_VOL Then Exit Sub
            amt = Sav_Arrears(ref, CDate(d))
            If amt <= 0 Then
                Set acc = Data_GetRecord("tblSavingsAcc", ref)
                If Not acc Is Nothing Then amt = NzNum(acc("InstAmount"))
            End If
        Case "Loan": amt = Loan_DueNow(ref, CDate(d))
        Case "Bill": amt = Bill_DueWithFee(ref, CDate(d))
        Case "LoanFee": amt = Loan_FeeDue(ref)
        Case Else: Exit Sub
    End Select
    txtAmount.Text = IIf(amt > 0, FmtMoney(amt, False), "")
End Sub

' Click a line: its type, account and amount come into the boxes below; "Change" saves it back.
Private Sub lstLines_Click()
    Dim lt As String
    If lstLines.ListIndex < 0 Then Exit Sub
    mEdit = lstLines.ListIndex
    lt = CStr(lstLines.List(mEdit, 0))
    UI_SetComboCode cboLineType, lt
    If cboLineRef.ListCount > 0 Then UI_SetComboCode cboLineRef, CStr(lstLines.List(mEdit, 1))
    If lt = "Other" Then UI_SetComboCode cboLineRef, CStr(lstLines.List(mEdit, 1))
    txtQty.Text = IIf(Val(lstLines.List(mEdit, 2)) > 0, CStr(lstLines.List(mEdit, 2)), "")
    txtAmount.Text = CStr(lstLines.List(mEdit, 4))
    btnAddLine.Caption = T("easy.change")
    txtAmount.SetFocus
End Sub

Private Sub EndEdit()
    mEdit = -1
    btnAddLine.Caption = T("col.add")
End Sub

Private Sub txtQty_Change()
    Dim ok As Boolean, q As Double
    q = ParseAmount(txtQty.Text, ok)
    If ok And q > 0 Then txtAmount.Text = FmtMoney(q * Shr_FaceValue(), False)
End Sub

Private Sub btnAddLine_Click()
    Dim lt As String, ref As String, amt As Double, q As Double, ok As Boolean
    UI_SetError Me, ""
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    lt = UI_ComboCode(cboLineType)
    If LenB(lt) = 0 Then Exit Sub
    If lt = "Savings" Or lt = "Loan" Or lt = "LoanFee" Or lt = "Bill" Or lt = "Other" Then
        ref = UI_ComboCode(cboLineRef)
        If LenB(ref) = 0 Then UI_SetError Me, T("fld.required"): Exit Sub
    End If
    If lt = "AdmissionFee" Or lt = "FormFee" Or lt = "PassbookFee" Then ref = mMember
    If lt = "Share" Then
        q = ParseAmount(txtQty.Text, ok)
        If Not ok Or q <= 0 Or q <> Int(q) Then UI_SetError Me, T("shr.err.qty"): Exit Sub
        ref = mMember
    End If
    If Not UI_GetAmount(Me, txtAmount, amt) Then Exit Sub
    If mEdit >= 0 And mEdit < lstLines.ListCount Then         ' change the clicked line in place
        lstLines.RemoveItem mEdit
    End If
    AddLine lt, ref, CLng(q), amt
    If mEdit >= 0 And mEdit < lstLines.ListCount - 1 Then MoveLast mEdit
    EndEdit
    txtAmount.Text = "": txtQty.Text = ""
    UpdateTotal
End Sub

' The changed line was added at the end: move it back to where it was.
Private Sub MoveLast(ByVal pos As Long)
    Dim i As Long, j As Long, last As Long, v(0 To 4) As Variant
    last = lstLines.ListCount - 1
    For j = 0 To 4: v(j) = lstLines.List(last, j): Next j
    For i = last To pos + 1 Step -1
        For j = 0 To 4: lstLines.List(i, j) = lstLines.List(i - 1, j): Next j
    Next i
    For j = 0 To 4: lstLines.List(pos, j) = v(j): Next j
End Sub

Private Sub btnRemove_Click()
    If lstLines.ListIndex >= 0 Then lstLines.RemoveItem lstLines.ListIndex
    EndEdit
    UpdateTotal
End Sub

Private Sub lstLines_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnRemove_Click
End Sub

Private Function Total() As Double
    Dim i As Long, ok As Boolean
    For i = 0 To lstLines.ListCount - 1
        Total = Total + ParseAmount(CStr(lstLines.List(i, 4)), ok)
    Next i
End Function

Private Sub UpdateTotal()
    Dim tx As Double
    tx = Total()
    lblTotal.Caption = T("col.total") & ": " & FmtMoney(tx) & vbLf & AmountInWords(tx)
    lblTotal.Font.Bold = True
End Sub

Private Sub cboPayMode_Change()
    If cboPayMode.ListIndex >= 0 Then UI_SetComboCode cboCashAcc, PayModeAccount(UI_ComboCode(cboPayMode))
    txtTrxRef.Enabled = (UI_ComboCode(cboPayMode) <> "Cash")
End Sub

Private Sub btnSave_Click()
    Dim hdr As Object, lines As New Collection, i As Long, d As Date, rid As String, ok As Boolean, newSav As String
    Dim waits As Boolean
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("COLLECT") Then Exit Sub
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    If lstLines.ListCount = 0 Then UI_SetError Me, T("rcpt.err.nolines"): Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_Confirm(TF("col.confirm", FmtMoney(Total()), Mem_Name(mMember))) Then Exit Sub
    waits = Fa_Required()
    For i = 0 To lstLines.ListCount - 1                     ' "new voluntary savings": open the account now
        If CStr(lstLines.List(i, 1)) = NEW_VOL And Not waits Then   ' (for approval: when the Admin approves)
            If LenB(newSav) = 0 Then newSav = Sav_Open(mMember, "Voluntary", 0, 0, Easy_LastRate("Voluntary"), d)
            lstLines.List(i, 1) = newSav
        End If
    Next i
    For i = 0 To lstLines.ListCount - 1
        lines.Add Rcpt_NewLine(CStr(lstLines.List(i, 0)), ParseAmount(CStr(lstLines.List(i, 4)), ok), CStr(lstLines.List(i, 1)), _
            CLng(Val(lstLines.List(i, 2))), IIf(lstLines.List(i, 0) = "Other", CStr(lstLines.List(i, 1)), ""), txtNote.Text)
    Next i
    Set hdr = NewDict()
    hdr("ReceiptDate") = d: hdr("MemberID") = mMember: hdr("PayMode") = UI_ComboCode(cboPayMode)
    hdr("CashBankAccount") = UI_ComboCode(cboCashAcc): hdr("TrxRef") = txtTrxRef.Text: hdr("Note") = txtNote.Text
    If waits Then                                           ' field officer: kept for the Admin
        Fa_Submit hdr, lines
        Me.Hide
        UI_Info T("fa.submitted")
        Exit Sub
    End If
    rid = Rcpt_Post(hdr, lines)
    Me.Hide
    UI_Defer "R_Receipt", rid
    UI_Defer "UI_AskPreview", "rptReceipt", "col.printnow"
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
