'===============================================================================
' frmTransfer (v1.8.0) - moves all active members of one field officer (optionally one
' group / area) to another officer. Their open loans follow; every move is kept in
' tblOfficerHistory. A single member is moved in the member form (Field officer).
' v1.11.0: "To" is type-or-pick - a new field officer's name is added on transfer.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    Dim a As Variant, r() As Variant, i As Long
    UI_StyleForm Me, "rb.btnTransfer"
    UI_Captions Me, Array("lblHint=fld.transferhint", "lblFrom=hdr.FromOfficerID", "lblTo=hdr.ToOfficerID", _
        "lblArea=rp.ref.area", "lblDate=col.date", "lblNote=col.note", "btnTransfer=fld.transfer")
    UI_FillRef cboFrom, "officer"
    UI_FillRef cboTo, "officer"
    Easy_TypeBox cboTo
    a = App_RefList("area")
    cboArea.ColumnCount = 2: cboArea.BoundColumn = 1: cboArea.TextColumn = 2: cboArea.ColumnWidths = "0 pt;": cboArea.Style = 2
    cboArea.AddItem "": cboArea.List(0, 1) = T("rp.all")
    If Not IsEmpty(a) Then
        For i = 0 To UBound(a, 1)
            cboArea.AddItem CStr(a(i, 0)): cboArea.List(cboArea.ListCount - 1, 1) = CStr(a(i, 1))
        Next i
    End If
    cboArea.ListIndex = 0
    txtDate.Text = FmtDate(Date)
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnTransfer")
End Sub

Private Sub btnTransfer_Click()
    Dim d As Date, n As Long, toID As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("MEMBER_EDIT") Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If LenB(Easy_Clean(cboTo.Text)) = 0 Then UI_SetError Me, T("fld.required"): Exit Sub
    If Not UI_Confirm(TF("fld.confirmtransfer", cboFrom.Text, cboTo.Text)) Then Exit Sub
    toID = Easy_Resolve(cboTo, "officer")
    n = Fld_TransferAll(UI_ComboCode(cboFrom), toID, d, txtNote.Text, UI_ComboCode(cboArea))
    UI_SetOK Me, TF("fld.transferred", n)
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
