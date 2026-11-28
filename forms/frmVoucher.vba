'===============================================================================
' frmVoucher - manual vouchers (receipt / payment / journal / contra) and
' reversal of any voucher (void + mirror entry). Save is refused unless Dr = Cr.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    Dim r(0 To 3, 0 To 1) As Variant, k As Variant, i As Long
    UI_StyleForm Me, "rb.btnVoucher"
    UI_Captions Me, Array("lblDate=col.date", "lblType=vch.type", "lblNarr=vch.narration", "lblAccount=vch.account", _
        "lblMember=vch.memberno", "lblDr=rpt.debit", "lblCr=rpt.credit", "btnAdd=col.add", "btnRemove=col.remove", _
        "btnSave=btn.save", "lblRevHead=vch.revhead", "lblVNo=vch.voucherno", "lblReason=vch.reason", "btnReverse=vch.reverse")
    lblRevHead.Font.Bold = True
    For Each k In Array(VT_RECEIPT, VT_PAYMENT, VT_JOURNAL, VT_CONTRA)
        r(i, 0) = k: r(i, 1) = T("vch.t." & k): i = i + 1
    Next k
    cboType.ColumnCount = 2: cboType.BoundColumn = 1: cboType.TextColumn = 2: cboType.ColumnWidths = "0 pt;": cboType.Style = 2
    cboType.List = r
    cboType.ListIndex = 2
    UI_FillRef cboAccount, "acc"
    lstLines.ColumnCount = 6
    lstLines.ColumnWidths = "0 pt;440 pt;0 pt;160 pt;160 pt;150 pt"
    txtDate.Text = FmtDate(Date)
    txtDate.Font.Name = "Segoe UI": txtVNo.Font.Name = "Segoe UI"
    UpdateTotals
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnVoucher")
End Sub

Private Sub btnAdd_Click()
    Dim dr As Double, cr As Double, ok1 As Boolean, ok2 As Boolean, mid_ As String, acc As String
    UI_SetError Me, ""
    acc = UI_ComboCode(cboAccount)
    If LenB(acc) = 0 Then UI_SetError Me, T("fld.required"): Exit Sub
    dr = ParseAmount(txtDr.Text, ok1): cr = ParseAmount(txtCr.Text, ok2)
    If Not ok1 Or Not ok2 Or dr < 0 Or cr < 0 Or (dr > 0) = (cr > 0) Then UI_SetError Me, T("post.err.drcr"): Exit Sub
    If LenB(Trim$(txtMemberNo.Text)) > 0 Then
        mid_ = Mem_Resolve(txtMemberNo.Text)
        If LenB(mid_) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    End If
    lstLines.AddItem acc
    lstLines.List(lstLines.ListCount - 1, 1) = cboAccount.Text
    lstLines.List(lstLines.ListCount - 1, 2) = mid_
    lstLines.List(lstLines.ListCount - 1, 3) = IIf(LenB(mid_) > 0, Mem_No(mid_), "")
    lstLines.List(lstLines.ListCount - 1, 4) = IIf(dr > 0, FmtMoney(dr, False), "")
    lstLines.List(lstLines.ListCount - 1, 5) = IIf(cr > 0, FmtMoney(cr, False), "")
    txtDr.Text = "": txtCr.Text = "": txtMemberNo.Text = ""
    UpdateTotals
End Sub

Private Sub btnRemove_Click()
    If lstLines.ListIndex >= 0 Then lstLines.RemoveItem lstLines.ListIndex
    UpdateTotals
End Sub

Private Function Sum(ByVal col As Long) As Double
    Dim i As Long, ok As Boolean
    For i = 0 To lstLines.ListCount - 1
        Sum = Sum + ParseAmount(CStr(lstLines.List(i, col)), ok)
    Next i
    Sum = RoundHalfUp(Sum, 2)
End Function

Private Sub UpdateTotals()
    Dim d As Double, c As Double
    d = Sum(4): c = Sum(5)
    lblTotals.Caption = T("rpt.debit") & ": " & FmtMoney(d) & "    " & T("rpt.credit") & ": " & FmtMoney(c) & _
        IIf(d <> c, "    " & T("vch.diff") & ": " & FmtMoney(Abs(d - c)), "")
    lblTotals.ForeColor = IIf(d = c And d > 0, CLR_OK, CLR_ERR)
End Sub

Private Sub btnSave_Click()
    Dim lines As Collection, i As Long, d As Date, ok As Boolean, vid As String, msg As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("VOUCHER") Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If LenB(Trim$(txtNarr.Text)) = 0 Then UI_SetError Me, T("vch.err.narration"): txtNarr.SetFocus: Exit Sub
    Set lines = Post_NewLines()
    For i = 0 To lstLines.ListCount - 1
        Post_AddLine lines, CStr(lstLines.List(i, 0)), ParseAmount(CStr(lstLines.List(i, 4)), ok), _
            ParseAmount(CStr(lstLines.List(i, 5)), ok), CStr(lstLines.List(i, 2))
    Next i
    msg = Post_Validate(UI_ComboCode(cboType), d, lines)
    If LenB(msg) > 0 Then UI_SetError Me, msg: Exit Sub
    If ControlTouched(lines) Then
        If Not UI_Confirm(T("vch.warncontrol")) Then Exit Sub
    End If
    vid = Post_Voucher(UI_ComboCode(cboType), d, txtNarr.Text, "Manual", "", lines)
    Me.Hide
    UI_Defer "R_Voucher", vid
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' Manual entries on sub-ledger control accounts (shares, savings, loans, bills) bypass the
' member records; the user is warned and Diagnostics will show the difference.
Private Function ControlTouched(ByVal lines As Collection) As Boolean
    Dim d As Object
    For Each d In lines
        Select Case d("AccountCode")
            Case ACC_SHARE, Acc_For("SAV_COMPULSORY"), Acc_For("SAV_VOLUNTARY"), Acc_For("SAV_FDR"), Acc_For("SAV_DPS"), _
                 ACC_LOAN, ACC_BILL_RECV, Acc_ForOpt("INSURANCE_FUND"), Acc_ForOpt("PARTNER_CAPITAL"), _
                 Acc_ForOpt("PARTNER_DRAWINGS"), Acc_ForOpt("SALARY_ADVANCE"): ControlTouched = True
        End Select
    Next d
End Function

Private Sub btnReverse_Click()
    Dim vid As String, newID As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("VOUCHER") Then Exit Sub
    vid = App_ResolveRef("voucher", txtVNo.Text)
    If LenB(vid) = 0 Then UI_SetError Me, T("fld.notfound"): txtVNo.SetFocus: Exit Sub
    If LenB(Trim$(txtReason.Text)) = 0 Then UI_SetError Me, T("rcpt.err.reason"): txtReason.SetFocus: Exit Sub
    If NzStr(Data_GetRecord("tblVouchers", vid)("SourceModule")) = "Receipts" Then
        If Not UI_Confirm(T("vch.isreceipt")) Then Exit Sub
        Rcpt_Void NzStr(Data_GetRecord("tblVouchers", vid)("SourceID")), txtReason.Text
        UI_SetOK Me, T("vch.reversed")
        Exit Sub
    End If
    If NzStr(Data_GetRecord("tblVouchers", vid)("SourceModule")) <> "Manual" Then
        UI_SetError Me, TF("vch.err.source", NzStr(Data_GetRecord("tblVouchers", vid)("SourceModule")))
        Exit Sub
    End If
    If Not UI_Confirm(TF("vch.confirmreverse", txtVNo.Text)) Then Exit Sub
    newID = Post_Reverse(vid, txtReason.Text)
    Me.Hide
    UI_Defer "R_Voucher", newID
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
