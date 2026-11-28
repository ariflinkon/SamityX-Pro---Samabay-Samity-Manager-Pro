'===============================================================================
' frmApprovals (v1.8.0) - everything waiting for approval in one list: new members,
' new savings accounts, withdrawal requests (paid on approval) and applied loans
' (approved with a resolution number in the loan screen).
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnApprovals"
    UI_Captions Me, Array("lblHint=appr.hint", "lblCashAcc=col.cashacc", "lblDate=col.date", "lblNote=col.note", _
        "btnApprove=appr.approve", "btnReject=appr.reject", "btnLoanScreen=rb.btnLoanDisburse")
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    lstItems.ColumnCount = 6
    lstItems.ColumnWidths = "0 pt;0 pt;120 pt;260 pt;420 pt;130 pt"
    LoadItems
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnApprovals")
End Sub

Private Sub LoadItems()
    Dim a As Variant
    lstItems.Clear
    a = Wf_Pending()
    If Not IsEmpty(a) Then lstItems.List = a
End Sub

Private Function Decide(ByVal approve As Boolean) As Boolean
    Dim d As Date, vid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Function
    If lstItems.ListIndex < 0 Then UI_SetError Me, T("appr.err.select"): Exit Function
    If Not UI_GetDate(Me, txtDate, d) Then Exit Function
    vid = Wf_Decide(CStr(lstItems.List(lstItems.ListIndex, 0)), CStr(lstItems.List(lstItems.ListIndex, 1)), approve, _
                    UI_ComboCode(cboCashAcc), d, txtNote.Text)
    LoadItems
    If LenB(vid) > 0 Then
        Me.Hide
        UI_Defer "R_Voucher", vid
    Else
        UI_SetOK Me, T("msg.saved")
    End If
    Decide = True
    Exit Function
EH:
    UI_SetError Me, Err.Description
End Function

Private Sub btnApprove_Click()
    Decide True
End Sub

Private Sub btnReject_Click()
    If lstItems.ListIndex < 0 Then UI_SetError Me, T("appr.err.select"): Exit Sub
    If Not UI_Confirm(T("appr.confirmreject")) Then Exit Sub
    Decide False
End Sub

Private Sub btnLoanScreen_Click()
    Me.Hide
    UI_Defer "UI_ShowForm", "frmLoanDisburse"
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
