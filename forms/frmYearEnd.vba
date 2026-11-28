'===============================================================================
' frmYearEnd - compute the year (preview), post it with the AGM resolution
' number (closing + s.34 appropriation + dividends, months locked), then pay
' dividends in cash or credit them to savings.
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    Dim r(0 To 1, 0 To 1) As Variant
    UI_StyleForm Me, "rb.btnYearEnd"
    UI_Captions Me, Array("lblFY=ye.fy", "chkWeighted=ye.weighted", "btnCompute=ye.compute", "lblAGM=ye.agm", "btnPost=ye.post", _
        "lblDivHead=ye.divhead", "lblYE=ye.year", "lblPayMode=col.paymode", "lblCashAcc=col.cashacc", "lblPayDate=col.date", _
        "btnPayDiv=ye.paydiv")
    lblDivHead.Font.Bold = True
    txtFY.Text = FmtDate(FYStart(Date) - 1)
    chkWeighted.Value = (Setting_Get("DividendWeighted", "0") = "1")
    lstResult.ColumnCount = 2: lstResult.ColumnWidths = "330 pt;250 pt"
    r(0, 0) = "Cash": r(0, 1) = T("ye.paycash"): r(1, 0) = "Savings": r(1, 1) = T("ye.paysavings")
    cboPayMode.ColumnCount = 2: cboPayMode.BoundColumn = 1: cboPayMode.TextColumn = 2: cboPayMode.ColumnWidths = "0 pt;": cboPayMode.Style = 2
    cboPayMode.List = r: cboPayMode.ListIndex = 0
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    UI_FillRef cboYE, "yearend"
    txtPayDate.Text = FmtDate(Date)
    txtFY.Font.Name = "Segoe UI"
    ' v1.12.0: AGM decision number only when the committee is used (Settings > Rules)
    lblAGM.Visible = Committee_On(): txtAGM.Visible = Committee_On()
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnYearEnd")
End Sub

Private Sub btnCompute_Click()
    Dim d As Date, r As Object, rows() As Variant, k As Variant, i As Long, items As Variant
    On Error GoTo EH
    UI_SetError Me, ""
    If Not UI_GetDate(Me, txtFY, d) Then Exit Sub
    Set r = YE_Compute(d, chkWeighted.Value)
    items = Array("ye.r.fy", r("FY"), "ye.r.income", FmtMoney(r("Income")), "ye.r.expense", FmtMoney(r("Expense")), _
        "ye.r.net", FmtMoney(r("Income") - r("Expense")), "ye.r.priorloss", FmtMoney(r("PriorLoss")), _
        "ye.r.reserve", FmtMoney(r("Reserve")) & " (" & r("Rates")("RESERVE") & "%)", _
        "ye.r.badloan", FmtMoney(r("BadLoan")) & " (" & r("Rates")("BADLOAN") & "%)", _
        "ye.r.cdf", FmtMoney(r("CDF")) & " (" & r("Rates")("CDF") & "%)", _
        "ye.r.other", FmtMoney(r("Other")) & " (" & r("Rates")("OTHER") & "%)", _
        "ye.r.lossoffset", FmtMoney(r("LossOffset")), "ye.r.dividend", FmtMoney(r("Dividend")), _
        "ye.r.shareholders", r("Weights").Count, "ye.r.posted", IIf(YE_IsPosted(r("FY")), T("btn.yes"), T("btn.no")))
    ReDim rows(0 To (UBound(items) + 1) \ 2 - 1, 0 To 1)
    For i = 0 To UBound(items) Step 2
        rows(i \ 2, 0) = T(items(i)): rows(i \ 2, 1) = items(i + 1)
    Next i
    lstResult.List = rows
    If LenB(r("RateMsg")) > 0 Then UI_SetError Me, r("RateMsg")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnPost_Click()
    Dim d As Date, yid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("YEAREND") Then Exit Sub
    If Not UI_GetDate(Me, txtFY, d) Then Exit Sub
    If Committee_On() And LenB(Trim$(txtAGM.Text)) = 0 Then UI_SetError Me, T("ye.err.agm"): txtAGM.SetFocus: Exit Sub
    If Not UI_Confirm(TF("ye.confirm", FYLabel(d), txtAGM.Text)) Then Exit Sub
    Application.Cursor = xlWait
    yid = YE_Post(d, txtAGM.Text, chkWeighted.Value)
    Application.Cursor = xlDefault
    Me.Hide
    UI_Defer "R_ProfitDistribution", yid
    Exit Sub
EH:
    Application.Cursor = xlDefault
    UI_SetError Me, Err.Description
End Sub

Private Sub btnPayDiv_Click()
    Dim d As Date, n As Long, sk As Long
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("YEAREND") Then Exit Sub
    If LenB(UI_ComboCode(cboYE)) = 0 Then UI_SetError Me, T("fld.required"): Exit Sub
    If Not UI_GetDate(Me, txtPayDate, d) Then Exit Sub
    If Not UI_Confirm(T("ye.confirmpay")) Then Exit Sub
    n = YE_PayDividends(UI_ComboCode(cboYE), UI_ComboCode(cboPayMode), d, UI_ComboCode(cboCashAcc), sk)
    UI_SetOK Me, TF("ye.paid", n) & IIf(sk > 0, " " & TF("ye.skipped", sk), "")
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
