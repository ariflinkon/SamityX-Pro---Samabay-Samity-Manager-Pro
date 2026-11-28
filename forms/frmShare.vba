'===============================================================================
' frmShare - share transfer between members (resolution no. required) and refund.
' Share purchases are taken through the collection form (receipt).
'===============================================================================
Option Explicit

Private mMember As String

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnShare"
    UI_Captions Me, Array("lblFind=col.member", "btnFind=frm.search", "lblTrHead=shr.trhead", "lblTo=shr.to", "lblQty=col.qty", _
        "lblRes=shr.resolution", "lblDate=col.date", "btnTransfer=shr.transfer", "lblRfHead=shr.rfhead", "lblQtyR=col.qty", _
        "lblCashAcc=col.cashacc", "lblNote=col.note", "btnRefund=shr.refund", "lblBuyNote=shr.buynote")
    lblTrHead.Font.Bold = True: lblRfHead.Font.Bold = True
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    txtMember.Font.Name = "Segoe UI": txtTo.Font.Name = "Segoe UI"
    ' v1.12.0: decision number only when the committee is used (Settings > Rules); picked from a list
    lblRes.Visible = Committee_On(): txtRes.Visible = Committee_On()
    If Committee_On() Then Res_FillCombo txtRes
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnShare")
End Sub

Private Sub btnFind_Click()
    mMember = Frm_FindMember(Me)
    ShowHolding
End Sub

Private Sub ShowHolding()
    If LenB(mMember) = 0 Then lblHolding.Caption = "": Exit Sub
    lblHolding.Caption = TF("shr.holding", Shr_Qty(mMember), FmtMoney(Shr_FaceValue()), FmtMoney(Shr_Amount(mMember)))
End Sub

Private Function Qty(ByVal ctl As Object) As Long
    Dim ok As Boolean, q As Double
    q = ParseAmount(ctl.Text, ok)
    If ok And q > 0 And q = Int(q) Then Qty = CLng(q) Else UI_SetError Me, T("shr.err.qty")
End Function

Private Sub btnTransfer_Click()
    Dim toID As String, q As Long, d As Date
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SHARE") Then Exit Sub
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    toID = Mem_Resolve(txtTo.Text)
    If LenB(toID) = 0 Then UI_SetError Me, T("mem.err.notfound"): txtTo.SetFocus: Exit Sub
    q = Qty(txtQty): If q = 0 Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_Confirm(TF("shr.confirmtr", q, Mem_Name(mMember), Mem_Name(toID))) Then Exit Sub
    Shr_Transfer mMember, toID, q, d, txtRes.Text
    ShowHolding
    UI_SetOK Me, T("msg.saved")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnRefund_Click()
    Dim q As Long, d As Date, vid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SHARE") Then Exit Sub
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    q = Qty(txtQtyR): If q = 0 Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Mem_IsActive(mMember) Then
        If Not UI_Confirm(T("shr.confirmactive")) Then Exit Sub
    End If
    vid = Shr_Refund(mMember, q, d, UI_ComboCode(cboCashAcc), txtNote.Text)
    Me.Hide
    UI_Defer "R_Voucher", vid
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
