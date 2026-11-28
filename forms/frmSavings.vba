'===============================================================================
' frmSavings - members-only savings accounts: open (with collection frequency and
' profit mode), withdraw (or request a withdrawal when the approval step is on), close,
' break / mature a DPS or FDR, run the monthly FDR profit.
' Deposits are taken through the collection form (receipt).
' v1.10.0 FDR: term picked from a list (3 / 6 months, 1-10 years) or typed in months, profit paid
' at maturity / monthly / quarterly with a live preview (maturity date, profit per cycle, total);
' the Withdraw button pays the FDR's unpaid accrued profit in cash; a matured FDR is encashed
' with Break / mature; "This month's FDR profit" credits the cycles that ended and opens the report.
' v1.11.0 easy entry: "Take the first deposit now" opens the account and receives its first
' deposit (FDR principal / first instalment) on one money receipt; the profit rate offered is
' the one last used for that product.
'===============================================================================
Option Explicit

Private mMember As String
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnSavings"
    UI_Captions Me, Array("lblFind=col.member", "btnFind=frm.search", "lblOpenHead=sav.openhead", "lblProduct=sav.product", _
        "lblMonthly=sav.monthly", "lblTenure=sav.tenure", "lblRate=sav.rate", "btnOpen=sav.open", "lblWdHead=sav.wdhead", _
        "lblAmount=col.amount", "lblCashAcc=col.cashacc", "lblDate=col.date", "btnWithdraw=sav.withdraw", "lblNote=col.note", _
        "btnCloseAcc=sav.close", "lblFreq=fld.Frequency", "lblProfitMode=fdr.payout", "btnBreak=sav.breakbtn", _
        "btnProfitRun=sav.profitrun", "lblH1=sav.h.no", "lblH2=sav.h.type", "lblH3=sav.h.inst", "lblH4=sav.h.bal", _
        "lblH5=sav.h.status")
    lblOpenHead.Font.Bold = True: lblWdHead.Font.Bold = True
    lblH1.Font.Bold = True: lblH2.Font.Bold = True: lblH3.Font.Bold = True: lblH4.Font.Bold = True: lblH5.Font.Bold = True
    mLoading = True
    UI_FillCombo cboProduct, "SavingsProduct"
    UI_SetComboCode cboProduct, "Voluntary"
    UI_FillCombo cboFreq, "Frequency": UI_SetComboCode cboFreq, "Monthly"
    UI_FillCombo cboProfitMode, "ProfitMode": UI_SetComboCode cboProfitMode, "Maturity"
    UI_FillCombo cboTenure, "FdrTenure"                ' 3 / 6 months, 1 ... 10 years
    cboTenure.Style = 0: cboTenure.MatchEntry = 2: cboTenure.MatchRequired = False   ' or type any number of months
    UI_FillRef cboCashAcc, "cashacc", Acc_For("CASH")
    txtDate.Text = FmtDate(Date)
    txtMember.Font.Name = "Segoe UI"
    chkDepositNow.Caption = T("easy.depositnow"): chkDepositNow.Value = True
    lblMatInfo.WordWrap = True: lblMatInfo.ForeColor = CLR_NAVY
    lblSavTotal.Caption = "": lblSavTotal.Font.Bold = True: lblSavTotal.ForeColor = CLR_OK
    mLoading = False
    Fdr_AutoRun                                         ' FDR cycles that ended are credited once a day
    ProductChanged
    ShowFdrMonth
End Sub

' This month's FDR profit (all FDRs): credited, paid in cash, still unpaid.
Private Sub ShowFdrMonth()
    Dim a As Variant, i As Long, j As Long, tx As Variant, d1 As Double, d2 As Double, cr As Double, pd As Double, un As Double
    Dim dt As Double, st As String
    On Error GoTo Skip
    d1 = CDbl(DateSerial(Year(Date), Month(Date), 1)): d2 = CDbl(DateSerial(Year(Date), Month(Date) + 1, 0))
    a = Data_Select("tblSavingsAcc", "Product", "FDR")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            st = NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))
            If st = "Active" Or st = "Matured" Then un = un + Sav_ProfitUnpaid(NzStr(a(i, 1)))
            tx = Data_Select("tblSavingsTxn", "SavAccID", NzStr(a(i, 1)))
            If Not IsEmpty(tx) Then
                For j = 1 To UBound(tx, 1)
                    dt = NzNum(tx(j, Data_Col("tblSavingsTxn", "TxnDate")))
                    If dt >= d1 And dt <= d2 Then
                        Select Case NzStr(tx(j, Data_Col("tblSavingsTxn", "TxnType")))
                            Case "Profit": cr = cr + NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount")))
                            Case "ProfitPay": pd = pd + NzNum(tx(j, Data_Col("tblSavingsTxn", "Amount")))
                        End Select
                    End If
                Next j
            End If
        Next i
    End If
    lblFdrMonth.Caption = TF("fdr.monthline", MonthKey(Date), FmtMoney(cr), FmtMoney(pd), FmtMoney(un))
Skip:
End Sub

' Term in months: a picked list item, or a typed whole number of months (Bangla digits allowed).
Private Function TenureMonths(ByRef ok As Boolean) As Long
    Dim x As Double
    ok = False
    If cboTenure.ListIndex >= 0 Then
        TenureMonths = CLng(Val(UI_ComboCode(cboTenure))): ok = (TenureMonths > 0): Exit Function
    End If
    If LenB(Trim$(cboTenure.Text)) = 0 Then ok = True: Exit Function
    x = ParseAmount(cboTenure.Text, ok)
    If Not ok Or x <> Int(x) Or x < 0 Or x > 600 Then ok = False: Exit Function
    TenureMonths = CLng(x)
End Function

' FDR: the instalment box is the principal, collection frequency does not apply, payout
' (at maturity / monthly / quarterly) does. Other products work as before.
Private Sub ProductChanged()
    Dim fdrOn As Boolean
    If mLoading Then Exit Sub
    fdrOn = (UI_ComboCode(cboProduct) = "FDR")
    cboFreq.Enabled = Not fdrOn
    InstLabel
    If Easy_LastRate(UI_ComboCode(cboProduct)) > 0 Then txtRate.Text = CStr(Easy_LastRate(UI_ComboCode(cboProduct)))
    Select Case UI_ComboCode(cboProduct)
        Case "FDR", "DPS"                               ' a term is needed: 1 year unless one is given
            cboTenure.Enabled = True
            If LenB(Trim$(cboTenure.Text)) = 0 Then UI_SetComboCode cboTenure, "12"
        Case Else                                       ' compulsory / voluntary savings have no term
            cboTenure.ListIndex = -1: cboTenure.Text = "": cboTenure.Enabled = False
    End Select
    ' v2.0.0: compulsory / voluntary savings always get their profit every month (no maturity)
    Select Case UI_ComboCode(cboProduct)
        Case "Compulsory", "Voluntary"
            UI_SetComboCode cboProfitMode, "Monthly": cboProfitMode.Enabled = False
        Case Else
            cboProfitMode.Enabled = True
    End Select
    If fdrOn Then
        If UI_ComboCode(cboProfitMode) = "Maturity" Or LenB(UI_ComboCode(cboProfitMode)) = 0 Then UI_SetComboCode cboProfitMode, "Monthly"
    ElseIf UI_ComboCode(cboProfitMode) = "Quarterly" Then
        UI_SetComboCode cboProfitMode, "Maturity"
    End If
    UpdatePreview
End Sub

' Live preview while an account is being opened, in plain words (v1.12.0): what is deposited, the
' yearly profit rate, the profit it will earn and what the member gets at the end.
Private Sub UpdatePreview()
    Dim m As Double, r As Double, tn As Long, ok As Boolean, ok2 As Boolean, ok3 As Boolean, d As Variant, pm As String
    Dim n As Double, ppy As Double, prof As Double
    If mLoading Then Exit Sub
    lblMatInfo.Caption = ""
    m = ParseAmount(txtMonthly.Text, ok2): r = ParseAmount(txtRate.Text, ok3)
    If Not ok2 Then m = 0
    If Not ok3 Then r = 0
    d = ParseDate(txtDate.Text)
    Select Case UI_ComboCode(cboProduct)
        Case "FDR", "DPS"
            tn = TenureMonths(ok)
            If Not ok Or tn <= 0 Or IsEmpty(d) Then Exit Sub
        Case Else                                           ' general / compulsory savings: profit per year
            If r > 0 Then lblMatInfo.Caption = TF("sav.calc.gen", r, FmtMoney(IIf(m > 0, m, 10000), False, 0), _
                FmtMoney(IIf(m > 0, m, 10000) * r / 100#))
            ShowInfo lblMatInfo.Caption
            Exit Sub
    End Select
    If UI_ComboCode(cboProduct) = "FDR" Then
        pm = UI_ComboCode(cboProfitMode)
        If m <= 0 Or r <= 0 Then
            lblMatInfo.Caption = TF("fdr.preview0", FmtDate(DateAdd("m", tn, CDate(d))))
        Else
            lblMatInfo.Caption = TF("fdr.preview", FmtDate(DateAdd("m", tn, CDate(d))), ListLabel("ProfitMode", pm), _
                FmtMoney(Fdr_PeriodProfit(m, r, tn, pm)), FmtMoney(Fdr_TermProfit(m, r, tn, pm)), _
                FmtMoney(m + Fdr_TermProfit(m, r, tn, pm)), FmtMoney(m), r)
        End If
    ElseIf m > 0 Then                                       ' DPS: same formula as Sav_MaturityValue
        ppy = Loan_PeriodsPerYear(IIf(LenB(UI_ComboCode(cboFreq)) = 0, "Monthly", UI_ComboCode(cboFreq)))
        n = tn * ppy / 12#
        prof = RoundTaka(m * r / 100# / ppy * n * (n + 1) / 2#)
        lblMatInfo.Caption = TF("sav.calc.dps", FmtMoney(m), n, FmtMoney(m * n), r, FmtMoney(prof), _
            FmtDate(DateAdd("m", tn, CDate(d))), FmtMoney(m * n + prof))
    Else
        lblMatInfo.Caption = TF("fdr.preview0", FmtDate(DateAdd("m", tn, CDate(d))))
    End If
    ShowInfo lblMatInfo.Caption
End Sub

' v2.0.0: one large box under the account list for the preview of a new account, or the picked
' account's details and how its profit comes; the normal font size first, smaller only if needed.
Private Sub ShowInfo(ByVal text As String)
    If LenB(text) = 0 Then text = T("sav.profit.none")
    lblMatInfo.Caption = text
    UI_FitWrapLabel lblMatInfo, UI_FontSize()
End Sub

Private Sub cboProduct_Change()
    ProductChanged
End Sub

' The amount box: FDR principal, else the instalment of the chosen collection frequency.
Private Sub InstLabel()
    If UI_ComboCode(cboProduct) = "FDR" Then
        lblMonthly.Caption = T("fdr.principal")
    ElseIf UI_ComboCode(cboFreq) = "Monthly" Or LenB(UI_ComboCode(cboFreq)) = 0 Then
        lblMonthly.Caption = T("sav.monthly")
    Else
        lblMonthly.Caption = T("sav.instamt")
    End If
End Sub

Private Sub cboFreq_Change()
    If Not mLoading Then InstLabel
End Sub

Private Sub cboProfitMode_Change()
    UpdatePreview
End Sub

Private Sub cboTenure_Change()
    UpdatePreview
End Sub

Private Sub txtMonthly_Change()
    UpdatePreview
End Sub

Private Sub txtRate_Change()
    UpdatePreview
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnSavings")
    If LenB(mMember) > 0 Then LoadAccounts          ' balances changed while the screen was hidden (receipt)
End Sub

Private Sub btnFind_Click()
    mMember = Frm_FindMember(Me)
    LoadAccounts
End Sub

' Account list: no, type, instalment (amount / frequency), balance, status. The balance is what has
' been deposited - a new account shows 0 until its first deposit, so the instalment has its own column.
Private Sub LoadAccounts(Optional ByVal selectID As String = "")
    Dim a As Variant, r() As Variant, i As Long, acc As Object, tot As Double, n As Long
    lstAccounts.Clear
    lblSavTotal.Caption = ""
    If LenB(mMember) = 0 Then Exit Sub
    a = Sav_Accounts(mMember)
    If Not IsEmpty(a) Then
        ReDim r(0 To UBound(a, 1), 0 To 5)
        For i = 0 To UBound(a, 1)
            r(i, 0) = a(i, 0): r(i, 1) = a(i, 1): r(i, 2) = a(i, 2): r(i, 4) = a(i, 3): r(i, 5) = a(i, 4)
            Set acc = Data_GetRecord("tblSavingsAcc", CStr(a(i, 0)))
            If Not acc Is Nothing Then
                Select Case NzStr(acc("Status"))                   ' v2.0.0: total of all the member's accounts
                    Case "Active", "Matured": tot = tot + Sav_Balance(CStr(a(i, 0))): n = n + 1
                End Select
                If NzStr(acc("Product")) = "FDR" Then
                    r(i, 3) = FmtMoney(NzNum(acc("MonthlyAmount")), False) & " (" & T("sav.oncedeposit") & ")"
                ElseIf Sav_InstAmount(acc) > 0 Then
                    r(i, 3) = FmtMoney(Sav_InstAmount(acc), False) & " / " & ListLabel("Frequency", Sav_Frequency(acc))
                Else
                    r(i, 3) = "-"
                End If
            End If
        Next i
        UI_FillList lstAccounts, r, "0 pt;80 pt;110 pt;110 pt;80 pt;56 pt"
        lblSavTotal.Caption = TF("sav.total", FmtNum(n), FmtMoney(tot))
        If LenB(selectID) > 0 Then
            For i = 0 To lstAccounts.ListCount - 1
                If CStr(lstAccounts.List(i, 0)) = selectID Then lstAccounts.ListIndex = i: Exit For
            Next i
        End If
    End If
    btnWithdraw.Caption = T("sav.withdraw")
    UpdatePreview
End Sub

' v2.0.0: how the member gets the profit of the picked account, in one plain sentence.
Private Function ProfitHelp(ByVal sid As String, ByVal acc As Object) As String
    Select Case NzStr(acc("Product"))
        Case "FDR"
            ProfitHelp = TF("sav.profit.fdr", FmtMoney(Sav_ProfitUnpaid(sid)))
        Case "DPS"
            If NzStr(acc("ProfitMode")) = "Monthly" Then
                ProfitHelp = TF("sav.profit.dpsm", FmtMoney(Sav_ProfitPosted(sid)))
            Else
                ProfitHelp = TF("sav.profit.dps", FmtDate(acc("MaturityDate")))
            End If
        Case Else
            If NzNum(acc("ProfitRatePct")) > 0 Then
                ProfitHelp = TF("sav.profit.gen", FmtMoney(Sav_ProfitPosted(sid)))
            Else
                ProfitHelp = T("sav.profit.norate")
            End If
    End Select
End Function

Private Function SelectedAccount() As String
    If lstAccounts.ListIndex < 0 Then UI_SetError Me, T("sav.err.select"): Exit Function
    SelectedAccount = NzStr(lstAccounts.List(lstAccounts.ListIndex, 0))
End Function

Private Sub btnOpen_Click()
    Dim m As Double, tx As Double, r As Double, ok As Boolean, d As Date
    Dim sid As String, lines As Collection, hdr As Object, rid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SAVINGS") Then Exit Sub
    If LenB(mMember) = 0 Then UI_SetError Me, T("mem.err.notfound"): Exit Sub
    m = ParseAmount(txtMonthly.Text, ok): If Not ok Then UI_SetError Me, T("set.err.number"): Exit Sub
    tx = TenureMonths(ok): If Not ok Then UI_SetError Me, T("fdr.err.tenure"): Exit Sub
    If UI_ComboCode(cboProduct) = "FDR" And m <= 0 Then UI_SetError Me, T("fdr.err.principal"): Exit Sub
    If UI_ComboCode(cboProduct) = "DPS" And m <= 0 Then UI_SetError Me, T("sav.err.instzero"): txtMonthly.SetFocus: Exit Sub
    r = ParseAmount(txtRate.Text, ok): If Not ok Then UI_SetError Me, T("set.err.number"): Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    sid = Sav_Open(mMember, UI_ComboCode(cboProduct), m, CLng(tx), r, d, UI_ComboCode(cboFreq), UI_ComboCode(cboProfitMode))
    LoadAccounts sid
    If chkDepositNow.Value And m > 0 Then                ' first deposit on the same click: one money receipt
        If NzStr(Data_GetRecord("tblSavingsAcc", sid)("Status")) <> "Active" Then
            UI_SetOK Me, T("easy.depositlater"): Exit Sub
        End If
        If Not UI_Confirm(TF("easy.depositconfirm", FmtMoney(m), NzStr(Data_GetRecord("tblSavingsAcc", sid)("AccountNo")))) Then
            UI_SetOK Me, TF("sav.opened", NzStr(Data_GetRecord("tblSavingsAcc", sid)("AccountNo")), FmtMoney(m)): Exit Sub
        End If
        Set lines = New Collection
        lines.Add Rcpt_NewLine("Savings", m, sid)
        Set hdr = NewDict()
        hdr("ReceiptDate") = d: hdr("MemberID") = mMember: hdr("PayMode") = "Cash"
        hdr("CashBankAccount") = UI_ComboCode(cboCashAcc): hdr("Note") = txtNote.Text
        rid = Rcpt_Post(hdr, lines)
        Me.Hide
        UI_Defer "R_Receipt", rid
        UI_Defer "UI_AskPreview", "rptReceipt", "col.printnow"
        Exit Sub
    End If
    If NzStr(Data_GetRecord("tblSavingsAcc", sid)("Status")) <> "Active" Then
        UI_SetOK Me, T("easy.depositlater")
    ElseIf m > 0 Then
        UI_SetOK Me, TF("sav.opened", NzStr(Data_GetRecord("tblSavingsAcc", sid)("AccountNo")), FmtMoney(m))
    Else
        UI_SetOK Me, T("msg.saved")
    End If
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnWithdraw_Click()
    Dim sid As String, amt As Double, d As Date, vid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SAVINGS") Then Exit Sub
    sid = SelectedAccount(): If LenB(sid) = 0 Then Exit Sub
    If Not UI_GetAmount(Me, txtAmount, amt) Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If IsFdr(sid) Then                                  ' FDR: cash payout of the accrued profit only
        If amt > Sav_WithdrawLimit(sid) Then UI_SetError Me, TF("fdr.err.profitonly", FmtMoney(Sav_WithdrawLimit(sid))): Exit Sub
        If Not UI_Confirm(TF("fdr.confirmpay", FmtMoney(amt), lstAccounts.List(lstAccounts.ListIndex, 1), _
                             FmtMoney(Sav_WithdrawLimit(sid) - amt))) Then Exit Sub
    ElseIf Not UI_Confirm(TF("sav.confirmwd", FmtMoney(amt), lstAccounts.List(lstAccounts.ListIndex, 1))) Then
        Exit Sub
    End If
    If Setting_Get("ApprovalWorkflow", "0") = "1" Then             ' approval step: a request, paid when approved
        Sav_RequestWithdraw sid, amt, d, txtNote.Text
        UI_SetOK Me, T("appr.requested")
        Exit Sub
    End If
    vid = Sav_Withdraw(sid, amt, d, UI_ComboCode(cboCashAcc), txtNote.Text)
    Me.Hide
    UI_Defer "R_Voucher", vid
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnCloseAcc_Click()
    Dim sid As String, d As Date
    On Error GoTo EH
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SAVINGS") Then Exit Sub
    sid = SelectedAccount(): If LenB(sid) = 0 Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_Confirm(T("sav.confirmclose")) Then Exit Sub
    Sav_Close sid, d
    LoadAccounts
    UI_SetOK Me, T("msg.saved")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Function IsFdr(ByVal sid As String) As Boolean
    Dim acc As Object
    Set acc = Data_GetRecord("tblSavingsAcc", sid)
    If Not acc Is Nothing Then IsFdr = (NzStr(acc("Product")) = "FDR")
End Function

Private Sub lstAccounts_Click()
    Dim sid As String, acc As Object, bp As Object, d As Date, un As Double, p As Double, nx As Variant
    lblMatInfo.Caption = ""
    btnWithdraw.Caption = T("sav.withdraw")
    If lstAccounts.ListIndex < 0 Then Exit Sub
    sid = NzStr(lstAccounts.List(lstAccounts.ListIndex, 0))
    Set acc = Data_GetRecord("tblSavingsAcc", sid)
    If acc Is Nothing Then Exit Sub
    Select Case NzStr(acc("Product"))
        Case "DPS"
            d = Date
            Set bp = Sav_BreakPreview(sid, d)
            lblMatInfo.Caption = TF("sav.matinfo", FmtDate(acc("MaturityDate")), FmtMoney(Sav_MaturityValue(sid)), _
                FmtMoney(NzNum(bp("Payout"))))
        Case "FDR"
            btnWithdraw.Caption = T("fdr.withdrawbtn")
            un = Sav_ProfitUnpaid(sid): p = Sav_Principal(sid)
            txtAmount.Text = IIf(un > 0, FmtMoney(un, False), "")
            If NzStr(acc("Status")) = "Matured" Then
                Set bp = Sav_BreakPreview(sid, Date)
                lblMatInfo.Caption = TF("fdr.accmatured", FmtDate(acc("MaturityDate")), FmtMoney(p), FmtMoney(un), _
                    FmtMoney(NzNum(bp("Payout"))))
            Else
                nx = Fdr_NextCycleDate(sid, Date)
                lblMatInfo.Caption = TF("fdr.accinfo", FmtDate(acc("MaturityDate")), ListLabel("ProfitMode", NzStr(acc("ProfitMode"))), _
                    FmtMoney(Fdr_PeriodProfit(p, NzNum(acc("ProfitRatePct")), CLng(NzNum(acc("TenureMonths"))), NzStr(acc("ProfitMode")))), _
                    FmtMoney(un), IIf(IsEmpty(nx), "-", FmtDate(nx)))
            End If
    End Select
    ' v2.0.0: how this member gets the profit, under the account's details
    If LenB(lblMatInfo.Caption) > 0 Then
        ShowInfo lblMatInfo.Caption & vbLf & ProfitHelp(sid, acc)
    Else
        ShowInfo ProfitHelp(sid, acc)
    End If
End Sub

Private Sub btnBreak_Click()
    Dim sid As String, d As Date, bp As Object, vid As String
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SAVINGS") Then Exit Sub
    sid = SelectedAccount(): If LenB(sid) = 0 Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    Set bp = Sav_BreakPreview(sid, d)
    If LenB(bp("Error")) > 0 Then UI_SetError Me, bp("Error"): Exit Sub
    If Not UI_Confirm(TF("sav.confirmbreak", FmtMoney(bp("Balance")), FmtMoney(bp("Profit")), FmtMoney(bp("Fee")), _
                         FmtMoney(bp("Payout")))) Then Exit Sub
    vid = Sav_Break(sid, d, UI_ComboCode(cboCashAcc), txtNote.Text)
    LoadAccounts
    If LenB(vid) > 0 Then
        Me.Hide
        UI_Defer "R_Voucher", vid
    Else
        UI_SetOK Me, T("msg.saved")
    End If
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' This month's FDR profit: credits every FDR cycle that ended up to the date (each cycle once),
' marks matured FDRs, then opens the report of the month. Savings accounts that are not FDR and
' were opened with monthly profit before v1.10.0 get their calendar-month profit as before.
Private Sub btnProfitRun_Click()
    Dim d As Date, n As Long, failed As Long, matured As Long
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("SAVINGS") Then Exit Sub
    If Not UI_GetDate(Me, txtDate, d) Then Exit Sub
    If Not UI_Confirm(TF("fdr.confirmrun", FmtDate(d))) Then Exit Sub
    n = Fdr_Accrue(d, failed, matured)
    n = n + Sav_RunMonthlyProfit(d)
    LoadAccounts
    ShowFdrMonth
    If failed > 0 Then UI_SetError Me, TF("fdr.err.failed", failed): Exit Sub
    Me.Hide
    UI_Defer "R_FdrMonth", d, n, matured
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
