'===============================================================================
' frmSalary - prepare the month's salary sheet (once per staff + month) and pay
' each line (payment voucher). Staff records are edited in the record editor.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnSalary"
    UI_Captions Me, Array("lblMonth=bill.month", "btnPrepare=pay.prepare", "lblDeduction=pay.deduction", _
        "lblCashAcc=col.cashacc", "lblPayDate=col.date", "btnPay=pay.pay", "lblAdvance=pay.advdeduct", _
        "lblColName=pay.col.name", "lblColBasic=pay.col.basic", "lblColAllow=pay.col.allow", "lblColNet=pay.col.net", "lblColStatus=pay.col.status")
    txtMonth.Text = MonthKey(Date): txtPayDate.Text = FmtDate(Date): txtDeduction.Text = "0": txtAdvance.Text = "0"
    txtMonth.Font.Name = "Segoe UI"
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    lstPay.ColumnCount = 6: lstPay.ColumnWidths = "0 pt;360 pt;150 pt;150 pt;150 pt;120 pt"
    LoadMonth
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnSalary")
End Sub

Private Sub LoadMonth()
    Dim a As Variant, i As Long, m As String
    lstPay.Clear
    m = Trim$(ToAsciiDigits(txtMonth.Text))
    If Not Bill_ValidMonth(m) Then Exit Sub
    a = Data_Select("tblSalary", "PayMonth", m)
    If IsEmpty(a) Then Exit Sub
    For i = 1 To UBound(a, 1)
        lstPay.AddItem NzStr(a(i, 1))
        lstPay.List(lstPay.ListCount - 1, 1) = Staff_Name(NzStr(a(i, Data_Col("tblSalary", "StaffID"))))
        lstPay.List(lstPay.ListCount - 1, 2) = FmtMoney(NzNum(a(i, Data_Col("tblSalary", "Basic"))), False)
        lstPay.List(lstPay.ListCount - 1, 3) = FmtMoney(NzNum(a(i, Data_Col("tblSalary", "Allowance"))), False)
        lstPay.List(lstPay.ListCount - 1, 4) = FmtMoney(NzNum(a(i, Data_Col("tblSalary", "NetPay"))), False)
        lstPay.List(lstPay.ListCount - 1, 5) = IIf(LenB(NzStr(a(i, Data_Col("tblSalary", "VoucherID")))) > 0, T("pay.paid"), T("pay.due"))
    Next i
End Sub

Private Sub lstPay_Click()
    Dim r As Object, b As Double
    lblAdvInfo.Caption = ""
    If lstPay.ListIndex < 0 Then Exit Sub
    Set r = Data_GetRecord("tblSalary", NzStr(lstPay.List(lstPay.ListIndex, 0)))
    If r Is Nothing Then Exit Sub
    b = Adv_Balance(NzStr(r("StaffID")), Date)
    If b > 0 Then lblAdvInfo.Caption = TF("pay.advinfo", FmtMoney(b))
End Sub

Private Sub txtMonth_AfterUpdate()
    LoadMonth
End Sub

Private Sub btnPrepare_Click()
    Dim n As Long
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("PAYROLL") Then Exit Sub
    n = Pay_Prepare(Trim$(ToAsciiDigits(txtMonth.Text)))
    LoadMonth
    UI_SetOK Me, TF("pay.prepared", n)
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnPay_Click()
    Dim d As Date, ded As Double, adv As Double
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("PAYROLL") Then Exit Sub
    If lstPay.ListIndex < 0 Then UI_SetError Me, T("pay.err.select"): Exit Sub
    If Not UI_GetAmount(Me, txtDeduction, ded, True) Then Exit Sub
    If Not UI_GetAmount(Me, txtAdvance, adv, True) Then Exit Sub
    If Not UI_GetDate(Me, txtPayDate, d) Then Exit Sub
    Pay_Pay NzStr(lstPay.List(lstPay.ListIndex, 0)), d, ded, UI_ComboCode(cboCashAcc), adv
    LoadMonth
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
