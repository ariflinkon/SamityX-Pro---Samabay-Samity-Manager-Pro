'===============================================================================
' frmSettle - exit settlement (resigned / expelled / deceased): shares + savings
' + unpaid dividend - loan and bill dues; a deceased member's balance is paid to
' the nominee. Every step is a normal voucher.
'===============================================================================
Option Explicit

Private mKeyID As String

Public Sub Setup(ByVal memberID As String)
    Dim r(0 To 2, 0 To 1) As Variant, k As Variant, i As Long
    mKeyID = memberID
    UI_StyleForm Me, "mem.exit"
    UI_Captions Me, Array("lblStatus=mem.Status", "lblDate=col.date", "lblCashAcc=col.cashacc", "lblNote=col.note", "btnSettle=mem.settle")
    For Each k In Array("Resigned", "Expelled", "Deceased")
        r(i, 0) = k: r(i, 1) = ListLabel("MemberStatus", CStr(k)): i = i + 1
    Next k
    cboStatus.ColumnCount = 2: cboStatus.BoundColumn = 1: cboStatus.TextColumn = 2: cboStatus.ColumnWidths = "0 pt;": cboStatus.Style = 2
    cboStatus.List = r: cboStatus.ListIndex = 0
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    ShowPreview
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("mem.exit")
End Sub

Private Sub ShowPreview()
    Dim p As Object, m As Object
    Set m = Mem_Get(mKeyID)
    Set p = Mem_SettlementPreview(mKeyID, Date)
    lblPreview.Caption = NzStr(m("MemberNo")) & " - " & NzStr(m("NameBn")) & vbLf & vbLf & _
        TF("mem.preview", FmtMoney(p("Shares")), FmtMoney(p("Savings")), FmtMoney(p("Dividend")), _
           FmtMoney(p("Loans")), FmtMoney(p("Bills")), FmtMoney(p("Net"))) & vbLf & vbLf & _
        T("mem.NomineeName") & ": " & NzStr(m("NomineeName"))
    lblPreview.ForeColor = IIf(p("Net") >= 0, CLR_TEXT, CLR_ERR)
End Sub

Private Sub btnSettle_Click()
    Dim d As Date, net As Double
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("MEMBER_EDIT") Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_Confirm(TF("mem.confirmsettle", cboStatus.Text)) Then Exit Sub
    Application.Cursor = xlWait
    net = Mem_Settle(mKeyID, UI_ComboCode(cboStatus), d, UI_ComboCode(cboCashAcc), txtNote.Text)
    Application.Cursor = xlDefault
    UI_Info TF("mem.settled", FmtMoney(net))
    Me.Hide
    UI_Defer "R_MemberStatement", mKeyID, FYStart(d), d
    Exit Sub
EH:
    Application.Cursor = xlDefault
    UI_SetError Me, Err.Description
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
