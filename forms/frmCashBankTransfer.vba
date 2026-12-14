'===============================================================================
' frmCashBankTransfer (v2.1.0) - money moved between the society's own cash, bank and mobile
' wallet accounts (Accounts > Cash / bank transfer). Not frmTransfer (that moves members between
' field officers).
'   1 pick the kind: cash -> bank (deposit), bank -> cash (withdrawal) or any two accounts
'   2 from / to account, each with its balance on the transfer date
'   3 date, amount, cheque / slip number, note -> green button
' Posting: Post_CashBankTransfer (one Contra voucher: Dr destination, Cr source). The voucher can be
' reversed in the voucher screen like any other. More than the source holds: asked first.
'===============================================================================
Option Explicit

Private mMode As String            ' "C2B", "B2C" or "ANY"
Private mLastVid As String

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnCashTransfer"
    UI_Captions Me, Array("btnCashToBank=ctr.c2b", "btnBankToCash=ctr.b2c", "btnCustom=ctr.any", _
        "lblFrom=ctr.from", "lblTo=ctr.to", "lblDate=col.date", "lblAmount=ctr.amount", "lblRef=ctr.refno", _
        "lblNote=ctr.note", "btnSave=ctr.save", "btnView=ctr.view", "btnSwap=ctr.swap")
    UI_FillRef cboFrom, "cashacc"
    UI_FillRef cboTo, "cashacc"
    cboFrom.Style = 2: cboTo.Style = 2
    txtDate.Text = FmtDate(Date)
    txtDate.Font.Name = "Segoe UI": txtAmount.Font.Name = "Segoe UI": txtRef.Font.Name = "Segoe UI"
    lblFromBal.ForeColor = CLR_NAVY: lblToBal.ForeColor = CLR_NAVY
    lblFromBal.Font.Bold = True: lblToBal.Font.Bold = True
    lblWords.ForeColor = CLR_MUTED
    btnView.Enabled = False
    SetMode "C2B"
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnCashTransfer")
End Sub

' Bank account used by the presets: the BANK role, else the first cash/bank account that is not cash.
Private Function DefaultBank() As String
    Dim a As Variant, i As Long, cash As String
    DefaultBank = Acc_ForOpt("BANK")
    If LenB(DefaultBank) > 0 Then
        If Acc_IsActive(DefaultBank) Then Exit Function
    End If
    DefaultBank = ""
    cash = Acc_ForOpt("CASH")
    a = App_RefList("cashacc")
    If IsEmpty(a) Then Exit Function
    For i = 0 To UBound(a, 1)
        If CStr(a(i, 0)) <> cash Then DefaultBank = CStr(a(i, 0)): Exit Function
    Next i
End Function

Private Sub SetMode(ByVal m As String)
    mMode = m
    UI_SetButtonRole btnCashToBank, IIf(m = "C2B", "tabon", "tab")
    UI_SetButtonRole btnBankToCash, IIf(m = "B2C", "tabon", "tab")
    UI_SetButtonRole btnCustom, IIf(m = "ANY", "tabon", "tab")
    Select Case m
        Case "C2B"
            UI_SetComboCode cboFrom, Acc_ForOpt("CASH")
            UI_SetComboCode cboTo, DefaultBank()
        Case "B2C"
            UI_SetComboCode cboFrom, DefaultBank()
            UI_SetComboCode cboTo, Acc_ForOpt("CASH")
    End Select
    ShowBalances
End Sub

Private Sub btnCashToBank_Click()
    SetMode "C2B"
End Sub

Private Sub btnBankToCash_Click()
    SetMode "B2C"
End Sub

Private Sub btnCustom_Click()
    SetMode "ANY"
    cboFrom.SetFocus
End Sub

Private Sub btnSwap_Click()
    Dim f As String, t_ As String
    f = UI_ComboCode(cboFrom): t_ = UI_ComboCode(cboTo)
    UI_SetComboCode cboFrom, t_
    UI_SetComboCode cboTo, f
    ShowBalances
End Sub

Private Function OnDate() As Date
    Dim d As Variant
    d = ParseDate(txtDate.Text)
    If IsEmpty(d) Then OnDate = Date Else OnDate = CDate(d)
End Function

' Balance of each picked account on the transfer date; the same account twice is shown at once.
Private Sub ShowBalances()
    Dim f As String, t_ As String, d As Date
    d = OnDate()
    f = UI_ComboCode(cboFrom): t_ = UI_ComboCode(cboTo)
    lblFromBal.Caption = IIf(LenB(f) > 0, TF("ctr.balance", FmtDate(d), FmtMoney(Acc_Balance(f, d))), "")
    lblToBal.Caption = IIf(LenB(t_) > 0, TF("ctr.balance", FmtDate(d), FmtMoney(Acc_Balance(t_, d))), "")
    lblFromBal.ForeColor = IIf(LenB(f) > 0 And Acc_Balance(f, d) < 0, CLR_ERR, CLR_NAVY)
    If LenB(f) > 0 And f = t_ Then UI_SetError Me, T("ctr.err.same") Else UI_SetError Me, ""
End Sub

Private Sub cboFrom_Change()
    If mMode <> "ANY" And cboFrom.ListIndex >= 0 Then
        If (mMode = "C2B" And UI_ComboCode(cboFrom) <> Acc_ForOpt("CASH")) Or _
           (mMode = "B2C" And UI_ComboCode(cboFrom) = Acc_ForOpt("CASH")) Then SetModeOnly "ANY"
    End If
    ShowBalances
End Sub

Private Sub cboTo_Change()
    If mMode <> "ANY" And cboTo.ListIndex >= 0 Then
        If (mMode = "B2C" And UI_ComboCode(cboTo) <> Acc_ForOpt("CASH")) Or _
           (mMode = "C2B" And UI_ComboCode(cboTo) = Acc_ForOpt("CASH")) Then SetModeOnly "ANY"
    End If
    ShowBalances
End Sub

' Tab look only (the accounts the user picked stay).
Private Sub SetModeOnly(ByVal m As String)
    mMode = m
    UI_SetButtonRole btnCashToBank, IIf(m = "C2B", "tabon", "tab")
    UI_SetButtonRole btnBankToCash, IIf(m = "B2C", "tabon", "tab")
    UI_SetButtonRole btnCustom, IIf(m = "ANY", "tabon", "tab")
End Sub

Private Sub txtDate_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ShowBalances
End Sub

Private Sub txtAmount_Change()
    Dim ok As Boolean, x As Double
    x = ParseAmount(txtAmount.Text, ok)
    If ok And x > 0 Then lblWords.Caption = AmountInWords(x) Else lblWords.Caption = ""
End Sub

Private Sub btnSave_Click()
    Dim d As Date, amt As Double, f As String, t_ As String, msg As String, bal As Currency
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("VOUCHER") Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_GetAmount(Me, txtAmount, amt) Then Exit Sub
    f = UI_ComboCode(cboFrom): t_ = UI_ComboCode(cboTo)
    msg = Post_TransferProblem(f, t_, d, amt)
    If LenB(msg) > 0 Then UI_SetError Me, msg: Exit Sub
    bal = Acc_Balance(f, d)
    If CCur(RoundHalfUp(amt, 2)) > bal Then
        If Not UI_Confirm(TF("ctr.warnbal", Acc_Name(f), FmtMoney(bal), FmtMoney(amt))) Then Exit Sub
    End If
    If Not UI_Confirm(TF("ctr.confirm", FmtMoney(amt), Acc_Name(f), Acc_Name(t_), FmtDate(d))) Then Exit Sub
    mLastVid = Post_CashBankTransfer(f, t_, d, amt, txtRef.Text, txtNote.Text)
    UI_SetOK Me, TF("ctr.saved", NzStr(Data_GetRecord("tblVouchers", mLastVid)("VoucherNo")))
    btnView.Enabled = True
    txtAmount.Text = "": txtRef.Text = "": txtNote.Text = ""
    ShowBalances
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' The voucher just saved (print or PDF from the voucher page).
Private Sub btnView_Click()
    If LenB(mLastVid) = 0 Then Exit Sub
    Me.Hide
    UI_Defer "R_Voucher", mLastVid
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
