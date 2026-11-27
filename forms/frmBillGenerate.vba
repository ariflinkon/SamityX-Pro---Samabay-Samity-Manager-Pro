'===============================================================================
' frmBillGenerate (COLONY) - one-click monthly bills (never twice for the same
' month + unit + head), special levy, bill printing (2 or 4 per page), void an
' unpaid bill. Units and bill heads are edited in the record editor.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    Dim a As Variant, i As Long
    UI_StyleForm Me, "rb.btnBillGenerate"
    UI_Captions Me, Array("lblMonth=bill.month", "lblBillDate=col.date", "lblHeads=bill.heads", "chkLevy=bill.levy", _
        "lblLevyAmt=bill.levyamt", "btnGenerate=bill.generate", "btnPrint2=bill.print2", "btnPrint4=bill.print4", _
        "btnUnits=rb.btnUnits", "lblVoidHead=bill.voidhead", "lblBillNo=bill.billno", "lblReason=vch.reason", "btnVoidBill=bill.void")
    lblVoidHead.Font.Bold = True
    txtMonth.Text = MonthKey(Date): txtBillDate.Text = FmtDate(DateSerial(Year(Date), Month(Date), 1))
    txtMonth.Font.Name = "Segoe UI"
    lstHeads.ColumnCount = 3: lstHeads.ColumnWidths = "0 pt;300 pt;150 pt"
    a = Data_GetAll("tblBillHeads")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblBillHeads", "IsActive"))) <> 0 Then
                lstHeads.AddItem NzStr(a(i, 1))
                lstHeads.List(lstHeads.ListCount - 1, 1) = NzStr(a(i, Data_Col("tblBillHeads", IIf(Lang_Current() = "en", "Name_en", "Name_bn"))))
                lstHeads.List(lstHeads.ListCount - 1, 2) = ListLabel("BasisType", NzStr(a(i, Data_Col("tblBillHeads", "BasisType"))))
                lstHeads.Selected(lstHeads.ListCount - 1) = (NzNum(a(i, Data_Col("tblBillHeads", "Recurring"))) <> 0)
            End If
        Next i
    End If
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnBillGenerate")
End Sub

Private Sub btnGenerate_Click()
    Dim heads As New Collection, i As Long, d As Date, n As Long, levy As Double, m As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("BILLING") Then Exit Sub
    m = Trim$(ToAsciiDigits(txtMonth.Text))
    If Not Bill_ValidMonth(m) Then UI_SetError Me, T("bill.err.month"): Exit Sub
    If Not UI_GetDate(Me, txtBillDate, d) Then Exit Sub
    For i = 0 To lstHeads.ListCount - 1
        If lstHeads.Selected(i) Then heads.Add CStr(lstHeads.List(i, 0))
    Next i
    If heads.Count = 0 Then UI_SetError Me, T("bill.err.noheads"): Exit Sub
    If chkLevy.Value Then
        If Not UI_GetAmount(Me, txtLevyAmt, levy) Then Exit Sub
    End If
    If Not UI_Confirm(TF("bill.confirm", m, heads.Count)) Then Exit Sub
    Application.Cursor = xlWait
    n = Bill_Generate(m, d, heads, levy)
    Application.Cursor = xlDefault
    If n = 0 Then UI_SetOK Me, T("bill.none") Else UI_SetOK Me, TF("bill.done", n, m)
    Exit Sub
EH:
    Application.Cursor = xlDefault
    UI_SetError Me, Err.Description
End Sub

Private Sub PrintBills(ByVal perPage As Long)
    Dim m As String
    m = Trim$(ToAsciiDigits(txtMonth.Text))
    If Not Bill_ValidMonth(m) Then UI_SetError Me, T("bill.err.month"): Exit Sub
    Me.Hide
    UI_Defer "R_BillsPrint", m, perPage
End Sub

Private Sub btnPrint2_Click()
    PrintBills 2
End Sub

Private Sub btnPrint4_Click()
    PrintBills 4
End Sub

Private Sub btnUnits_Click()
    UI_ShowRecord "tblUnits"
End Sub

Private Sub btnVoidBill_Click()
    Dim r As Long, id As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("BILLING") Then Exit Sub
    r = Data_FindRow("tblBills", "BillNo", UCase$(Trim$(txtBillNo.Text)))
    If r = 0 Then UI_SetError Me, T("bill.err.notfound"): Exit Sub
    If LenB(Trim$(txtReason.Text)) = 0 Then UI_SetError Me, T("rcpt.err.reason"): Exit Sub
    id = NzStr(Data_Lo("tblBills").DataBodyRange.Cells(r, 1).Value2)
    If Not UI_Confirm(T("bill.confirmvoid")) Then Exit Sub
    Bill_Void id, txtReason.Text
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
