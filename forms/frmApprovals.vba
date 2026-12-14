'===============================================================================
' frmApprovals (v1.8.0) - everything waiting for approval in one list: new members,
' new savings accounts, withdrawal requests (paid on approval) and applied loans
' (approved with a resolution number in the loan screen).
' v2.1.0: field officers' collections (kind COLL, Admin only). Tick several items (or click one)
' and approve / reject them together; a clicked collection shows its lines below, where the Admin
' can correct a line amount before approving (kept in the audit log). "Approve all collections"
' approves the whole pending list after one question with the count and the total. The reason for
' a rejection (or a correction) is the note box. The dashboard is refreshed after collections.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnApprovals"
    UI_Captions Me, Array("lblHint=appr.hint", "lblCashAcc=col.cashacc", "lblDate=col.date", "lblNote=fa.note", _
        "btnApprove=appr.approve", "btnReject=appr.reject", "btnLoanScreen=rb.btnLoanDisburse", _
        "btnApproveAll=fa.approveall", "lblLines=fa.lines", "lblLineAmt=fa.lineamt", "btnLineSave=fa.linesave")
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    lstItems.ColumnCount = 6
    lstItems.ColumnWidths = "0 pt;0 pt;96 pt;200 pt;520 pt;110 pt"
    lstItems.MultiSelect = fmMultiSelectMulti               ' tick several, approve them together
    lstItems.ListStyle = fmListStyleOption
    lstLines.ColumnCount = 4
    lstLines.ColumnWidths = "0 pt;360 pt;110 pt;110 pt"
    lblInfo.ForeColor = CLR_MUTED
    txtLineAmt.Font.Name = "Segoe UI"
    btnApproveAll.Enabled = Fa_CanDecide()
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
    ShowLines ""
End Sub

' The item with the focus (the one last clicked), "" when none.
Private Function FocusKind() As String
    If lstItems.ListIndex >= 0 Then FocusKind = CStr(lstItems.List(lstItems.ListIndex, 0))
End Function

Private Function FocusID() As String
    If lstItems.ListIndex >= 0 Then FocusID = CStr(lstItems.List(lstItems.ListIndex, 1))
End Function

Private Sub lstItems_Change()
    If FocusKind() = "COLL" Then ShowLines FocusID() Else ShowLines ""
End Sub

' Lines of a pending collection (LineID, label, amount now, amount the officer typed).
Private Sub ShowLines(ByVal pendingID As String)
    Dim c As Collection, ln As Object, h As Object, lbl As String, canEdit As Boolean
    lstLines.Clear
    txtLineAmt.Text = ""
    lblInfo.Caption = ""
    canEdit = (LenB(pendingID) > 0) And Fa_CanDecide()
    lstLines.Enabled = (LenB(pendingID) > 0)
    txtLineAmt.Enabled = canEdit: btnLineSave.Enabled = canEdit
    If LenB(pendingID) = 0 Then Exit Sub
    Set c = Fa_Lines(pendingID)
    For Each ln In c
        If NzStr(ln("RefID")) = RCPT_NEWVOL Then lbl = T("easy.newvol") Else lbl = Rcpt_LineLabel(NzStr(ln("LineType")), NzStr(ln("RefID")))
        lstLines.AddItem NzStr(ln("LineID"))
        lstLines.List(lstLines.ListCount - 1, 1) = lbl
        lstLines.List(lstLines.ListCount - 1, 2) = FmtMoney(NzNum(ln("Amount")), False)
        If Abs(NzNum(ln("OrigAmount")) - NzNum(ln("Amount"))) > 0.004 Then
            lstLines.List(lstLines.ListCount - 1, 3) = T("fa.was") & " " & FmtMoney(NzNum(ln("OrigAmount")), False)
        End If
    Next ln
    Set h = Data_GetRecord("tblPendingReceipts", pendingID)
    If Not h Is Nothing Then
        lblInfo.Caption = TF("fa.info", NzStr(h("SubmittedBy")), ListLabel("Role", NzStr(h("SubmittedRole"))), _
            FmtDateTime(h("SubmittedAt")), ListLabel("PayMode", NzStr(h("PayMode"))) & _
            IIf(LenB(NzStr(h("TrxRef"))) > 0, " " & NzStr(h("TrxRef")), ""))
    End If
End Sub

Private Sub lstLines_Click()
    If lstLines.ListIndex < 0 Then Exit Sub
    txtLineAmt.Text = CStr(lstLines.List(lstLines.ListIndex, 2))
    If txtLineAmt.Enabled Then txtLineAmt.SetFocus
End Sub

' The Admin corrects the amount of the clicked line (reason = the note box, kept in the audit log).
Private Sub btnLineSave_Click()
    Dim amt As Double, pid As String, keep As Long
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If lstLines.ListIndex < 0 Then UI_SetError Me, T("fa.err.pickline"): Exit Sub
    If Not UI_GetAmount(Me, txtLineAmt, amt) Then Exit Sub
    pid = FocusID(): keep = lstItems.ListIndex
    Fa_SetLineAmount CStr(lstLines.List(lstLines.ListIndex, 0)), amt, txtNote.Text
    LoadItems
    If keep < lstItems.ListCount Then lstItems.ListIndex = keep
    ShowLines pid
    UI_SetOK Me, T("fa.linesaved")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' Ticked items, else the clicked one: Collection of Array(kind, id).
Private Function Chosen() As Collection
    Dim c As New Collection, i As Long
    For i = 0 To lstItems.ListCount - 1
        If lstItems.Selected(i) Then c.Add Array(CStr(lstItems.List(i, 0)), CStr(lstItems.List(i, 1)))
    Next i
    If c.Count = 0 And lstItems.ListIndex >= 0 Then c.Add Array(FocusKind(), FocusID())
    Set Chosen = c
End Function

Private Function Decide(ByVal approve As Boolean) As Boolean
    Dim d As Date, vid As String, items As Collection, it As Variant, nDone As Long, errs As String, coll As Boolean, lastVid As String
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Function
    Set items = Chosen()
    If items.Count = 0 Then UI_SetError Me, T("appr.err.select"): Exit Function
    If Not UI_GetDate(Me, txtDate, d) Then Exit Function
    For Each it In items
        vid = ""
        On Error Resume Next
        Err.Clear
        vid = Wf_Decide(CStr(it(0)), CStr(it(1)), approve, UI_ComboCode(cboCashAcc), d, txtNote.Text)
        If Err.Number <> 0 Then
            errs = errs & Err.Description & vbLf
        Else
            nDone = nDone + 1
            If it(0) = "COLL" Then coll = True
            If LenB(vid) > 0 Then lastVid = vid
        End If
        On Error GoTo 0
    Next it
    LoadItems
    If coll Then App_DashboardRefresh                       ' the dashboard shows the approved money at once
    If LenB(errs) > 0 Then
        UI_SetError Me, IIf(nDone > 0, TF("fa.partial", nDone) & " ", "") & errs
    ElseIf LenB(lastVid) > 0 And items.Count = 1 Then
        Me.Hide
        UI_Defer "R_Voucher", lastVid
    Else
        UI_SetOK Me, IIf(items.Count > 1, TF("fa.done", nDone), T("msg.saved"))
    End If
    Decide = (nDone > 0)
End Function

Private Sub btnApprove_Click()
    Decide True
End Sub

Private Sub btnReject_Click()
    Dim items As Collection, it As Variant
    UI_SetError Me, ""
    Set items = Chosen()
    If items.Count = 0 Then UI_SetError Me, T("appr.err.select"): Exit Sub
    For Each it In items                                    ' a field collection needs the reason
        If it(0) = "COLL" And LenB(Trim$(txtNote.Text)) = 0 Then UI_SetError Me, T("fa.err.reason"): txtNote.SetFocus: Exit Sub
    Next it
    If Not UI_Confirm(T("appr.confirmreject")) Then Exit Sub
    Decide False
End Sub

' Every pending field collection at once (end of the day), after one question with count and total.
Private Sub btnApproveAll_Click()
    Dim ids As New Collection, i As Long, n As Long, errs As String, tot As Double, ok As Boolean
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Fa_CanDecide() Then UI_SetError Me, T("fa.err.adminonly"): Exit Sub
    For i = 0 To lstItems.ListCount - 1
        If CStr(lstItems.List(i, 0)) = "COLL" Then
            ids.Add CStr(lstItems.List(i, 1))
            tot = tot + ParseAmount(CStr(lstItems.List(i, 5)), ok)
        End If
    Next i
    If ids.Count = 0 Then UI_SetError Me, T("fa.err.none"): Exit Sub
    If Not UI_Confirm(TF("fa.confirmall", FmtNum(ids.Count), FmtMoney(tot))) Then Exit Sub
    n = Fa_ApproveMany(ids, errs)
    LoadItems
    App_DashboardRefresh
    If LenB(errs) > 0 Then
        UI_SetError Me, TF("fa.partial", n) & " " & errs
    Else
        UI_SetOK Me, TF("fa.done", n)
    End If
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
