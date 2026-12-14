Attribute VB_Name = "modSamitiSmokeTests"
'===============================================================================
' modSamitiSmokeTests - DEV BUILD ONLY (the name ends in "Tests", so release builds
' leave it out). A smoke run of every option of the program, called at the end of
' App_RunTests:
'   * every record-editor table: a new record is saved (and voided where allowed),
'   * every report of the report picker, for the three society types and both
'     languages (with and without the officer / area filters),
'   * every UserForm is loaded with its Setup (not shown) and every report in the
'     picker list is selected once,
'   * the home dashboard, diagnostics and the sheet captions.
' A VBA run-time error (number 1..65535) is a failure. A refusal raised by the program
' itself (vbObjectError + n, e.g. "not enough savings") is normal and only counted.
' Every sheet, form caption and message is scanned for a raw string key ("[key]" or a
' bare tblLang key). Message boxes are answered automatically (gUIAuto).
'===============================================================================
Option Explicit

Private Const SMOKE_USER As String = "smoke_admin"
Private mRefused As Long
Private mReports As Long
Private mForms As Long
Private mSmokeMember As String

Public Sub Smoke_Run()
    Dim ty As Variant, lg As Variant, oldType As String, oldLang As String, oldPart As String, made As Boolean
    oldType = Setting_Get("SocietyType", "COLONY"): oldLang = Lang_Current(): oldPart = Setting_Get("PartnersEnabled", "0")
    mRefused = 0: mReports = 0: mForms = 0
    gUIAuto = vbNo: gUILog = "": gUIErrors = ""
    Test_Step "smoke login"
    made = Smoke_Login()
    Test_Check "smoke: admin session", Sec_Can("SETTINGS"), True
    If Not Sec_Can("SETTINGS") Then gUIAuto = 0: Exit Sub
    Test_Step "smoke seed"
    Smoke_Seed
    Test_Step "smoke records"
    Smoke_Records
    Test_Step "smoke ribbon actions"
    Smoke_Actions
    Smoke_FormFlows
    For Each ty In Array("COLONY", "TRADER", "MFI")
        Setting_Set "SocietyType", CStr(ty)
        For Each lg In Array("bn", "en")
            Lang_Set CStr(lg), False
            Lang_ApplySheets True
            Test_Step "smoke reports " & ty & "/" & lg
            Smoke_Reports CStr(ty) & "/" & lg
            Test_Step "smoke forms " & ty & "/" & lg
            Smoke_Forms CStr(ty) & "/" & lg
            Test_Step "smoke home " & ty & "/" & lg
            Smoke_Home CStr(ty) & "/" & lg
        Next lg
    Next ty
    Test_Step "smoke restore"
    Setting_Set "SocietyType", oldType
    Setting_Set "PartnersEnabled", oldPart
    Lang_Set oldLang, False
    Lang_ApplySheets True
    gUIAuto = 0
    If made Then Smoke_Logout
    Test_Check "smoke: reports run", mReports > 100, True
    Test_Check "smoke: forms loaded", mForms > 100, True
    Debug.Print "SMOKE: reports " & mReports & ", forms " & mForms & ", refusals " & mRefused
End Sub

'--- scripted screens: buttons pressed in code (CommandButton.Value = True runs its Click) -----
Private Sub FlowClick(ByVal f As Object, ByVal btn As String, ByVal what As String)
    Dim e As String
    On Error Resume Next
    f.Controls(btn).Value = True
    Smoke_Err "flow " & what & " " & btn
    e = ""
    e = f.Controls("lblErr").Caption
    If Smoke_IsVbaError(e) Then Test_Check "flow " & what & " " & btn & " (screen)", e, "no run-time error"
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub FlowDone(ByVal f As Object, ByVal what As String)
    On Error Resume Next
    Unload f
    UI_RunDeferred
    Smoke_Err "flow " & what & " (after the form)"
    Smoke_ScanSheet "flow " & what, ActiveSheet
    On Error GoTo 0
End Sub

' A VBA run-time error text shown on a screen's error line (handlers show Err.Description there).
Private Function Smoke_IsVbaError(ByVal s As String) As Boolean
    Dim k As Variant
    For Each k In Array("Type mismatch", "Object variable", "Subscript out of range", "Invalid procedure", "Overflow", _
                        "Division by zero", "Object required", "Invalid use of Null", "Application-defined", "Method '", _
                        "Run-time", "doesn't support", "Wrong number of arguments", "Invalid property", "Permission denied")
        If InStr(1, s, CStr(k), vbTextCompare) > 0 Then Smoke_IsVbaError = True: Exit Function
    Next k
End Function

' The everyday screens filled in and saved the way a user would, confirmations answered Yes.
Private Sub Smoke_FormFlows()
    Dim f As Object, mem As String, other As String, n0 As Long, vno As String, newMem As String, rec As Object
    Dim sid As String, i As Long
    On Error Resume Next
    gUIAuto = vbYes
    Setting_Set "SocietyType", "COLONY"
    mem = mSmokeMember
    other = FirstID("tblMembers", "Status", "Active")
    Test_Check "flow: two members", LenB(mem) > 0 And LenB(other) > 0 And mem <> other, True

    Test_Step "flow voucher"
    Set f = VBA.UserForms.Add("frmVoucher")
    UI_SetComboCode f.Controls("cboType"), VT_PAYMENT
    UI_SetComboCode f.Controls("cboAccount"), FirstRef("expenseacc")
    f.Controls("txtDr").Text = "75"
    FlowClick f, "btnAdd", "voucher"
    UI_SetComboCode f.Controls("cboAccount"), Acc_For("CASH")
    f.Controls("txtCr").Text = "75"
    FlowClick f, "btnAdd", "voucher"
    f.Controls("txtNarr").Text = "Smoke form voucher"
    n0 = Data_Count("tblVouchers")
    FlowClick f, "btnSave", "voucher"
    Test_Check "flow voucher saved", Data_Count("tblVouchers"), n0 + 1
    FlowDone f, "voucher"
    vno = NzStr(Data_RecordAt("tblVouchers", Data_Count("tblVouchers"))("VoucherNo"))
    Set f = VBA.UserForms.Add("frmVoucher")
    f.Controls("txtVNo").Text = vno
    f.Controls("txtReason").Text = "Smoke reversal"
    n0 = Data_Count("tblVouchers")
    FlowClick f, "btnReverse", "voucher reverse"
    Test_Check "flow voucher reversed", Data_Count("tblVouchers"), n0 + 1
    FlowDone f, "voucher reverse"

    Test_Step "flow cash to bank"                          ' v2.1.0: preset cash -> bank, one contra voucher
    Set f = VBA.UserForms.Add("frmCashBankTransfer")
    FlowClick f, "btnCashToBank", "cash transfer"
    Test_Check "flow transfer from = cash", UI_ComboCode(f.Controls("cboFrom")), Acc_For("CASH")
    Test_Check "flow transfer shows balance", LenB(f.Controls("lblFromBal").Caption) > 0, True
    f.Controls("txtAmount").Text = "40"
    f.Controls("txtRef").Text = "SMOKE-SLIP"
    n0 = Data_Count("tblVouchers")
    FlowClick f, "btnSave", "cash transfer"
    Test_Check "flow cash transfer saved", Data_Count("tblVouchers"), n0 + 1
    Test_Check "flow cash transfer is contra", NzStr(Data_RecordAt("tblVouchers", Data_Count("tblVouchers"))("VoucherType")), VT_CONTRA
    FlowClick f, "btnBankToCash", "cash transfer"
    Test_Check "flow transfer to = cash", UI_ComboCode(f.Controls("cboTo")), Acc_For("CASH")
    UI_SetComboCode f.Controls("cboTo"), UI_ComboCode(f.Controls("cboFrom"))
    f.Controls("txtAmount").Text = "10"
    n0 = Data_Count("tblVouchers")
    FlowClick f, "btnSave", "cash transfer same account"
    Test_Check "flow transfer same account refused", Data_Count("tblVouchers"), n0
    FlowDone f, "cash transfer"

    Test_Step "flow collect"
    Set f = VBA.UserForms.Add("frmCollect")
    f.Preset mem
    UI_SetComboCode f.Controls("cboLineType"), "Savings"
    f.Controls("txtAmount").Text = "150"
    FlowClick f, "btnAddLine", "collect"
    n0 = Data_Count("tblReceipts")
    FlowClick f, "btnSave", "collect"
    Test_Check "flow collect saved", Data_Count("tblReceipts"), n0 + 1
    FlowDone f, "collect"

    Test_Step "flow share"
    Set f = VBA.UserForms.Add("frmShare")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "share"
    f.Controls("txtTo").Text = Mem_No(other)
    f.Controls("txtQty").Text = "1"
    f.Controls("txtRes").Text = "SMK-SH"
    n0 = Shr_Qty(mem)
    FlowClick f, "btnTransfer", "share"
    Test_Check "flow share transferred", Shr_Qty(mem), n0 - 1
    FlowDone f, "share"

    Test_Step "flow savings"
    Set f = VBA.UserForms.Add("frmSavings")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "savings"
    UI_SetComboCode f.Controls("cboProduct"), "DPS"
    f.Controls("txtMonthly").Text = "500"
    f.Controls("cboTenure").Text = "12"
    f.Controls("txtRate").Text = "6"
    f.Controls("chkDepositNow").Value = True
    n0 = Data_Count("tblSavingsAcc")
    FlowClick f, "btnOpen", "savings"
    Test_Check "flow savings opened", Data_Count("tblSavingsAcc"), n0 + 1
    FlowDone f, "savings"

    ' New account without a first deposit: the list shows the instalment and balance 0, and says so.
    Test_Step "flow savings no deposit"
    Set f = VBA.UserForms.Add("frmSavings")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "savings2"
    UI_SetComboCode f.Controls("cboProduct"), "Voluntary"
    f.Controls("txtMonthly").Text = "300"
    f.Controls("chkDepositNow").Value = False
    FlowClick f, "btnOpen", "savings2"
    sid = NzStr(Data_RecordAt("tblSavingsAcc", Data_Count("tblSavingsAcc"))("SavAccID"))
    Test_Check "flow savings2 instalment saved", NzNum(Data_GetRecord("tblSavingsAcc", sid)("InstAmount")), 300
    Test_Check "flow savings2 row selected", NzStr(f.Controls("lstAccounts").List(f.Controls("lstAccounts").ListIndex, 0)), sid
    Test_Check "flow savings2 instalment shown", Left$(NzStr(f.Controls("lstAccounts").List(f.Controls("lstAccounts").ListIndex, 3)), 6), "300.00"
    Test_Check "flow savings2 balance shown", NzStr(f.Controls("lstAccounts").List(f.Controls("lstAccounts").ListIndex, 4)), "0.00"
    Test_Check "flow savings2 message names the account", InStr(f.Controls("lblErr").Caption, NzStr(Data_GetRecord("tblSavingsAcc", sid)("AccountNo"))) > 0, True
    FlowDone f, "savings2"

    ' New account with its first deposit (answered Yes), then a withdrawal from the same screen.
    Test_Step "flow savings deposit + withdraw"
    Set f = VBA.UserForms.Add("frmSavings")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "savings3"
    UI_SetComboCode f.Controls("cboProduct"), "Voluntary"
    f.Controls("txtMonthly").Text = "200"
    f.Controls("chkDepositNow").Value = True
    FlowClick f, "btnOpen", "savings3"
    sid = NzStr(Data_RecordAt("tblSavingsAcc", Data_Count("tblSavingsAcc"))("SavAccID"))
    Test_Check "flow savings3 first deposit", Sav_Balance(sid), 200
    FlowDone f, "savings3"
    Set f = VBA.UserForms.Add("frmSavings")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "savings4"
    For i = 0 To f.Controls("lstAccounts").ListCount - 1
        If CStr(f.Controls("lstAccounts").List(i, 0)) = sid Then f.Controls("lstAccounts").ListIndex = i
    Next i
    Test_Check "flow savings4 balance after deposit", NzStr(f.Controls("lstAccounts").List(f.Controls("lstAccounts").ListIndex, 4)), "200.00"
    f.Controls("txtAmount").Text = "50"
    FlowClick f, "btnWithdraw", "savings4"
    If Setting_Get("ApprovalWorkflow", "0") <> "1" Then Test_Check "flow savings4 withdrawn", Sav_Balance(sid), 150
    FlowDone f, "savings4"

    Test_Step "flow loan"
    Set f = VBA.UserForms.Add("frmLoanApply")
    f.Controls("txtMember").Text = Mem_No(mem)
    FlowClick f, "btnFind", "loan"
    f.Controls("txtAmount").Text = "400"
    f.Controls("txtN").Text = "4"
    f.Controls("txtGName").Text = "Smoke Guarantor"
    f.Controls("txtGMobile").Text = "01811000123"
    f.Controls("txtGAddr").Text = "Smoke address" & vbLf & "line 2"
    f.Controls("chkApproveNow").Value = True
    f.Controls("txtResNow").Text = "SMK-L1"
    FlowClick f, "btnCheck", "loan"
    n0 = Data_Count("tblLoans")
    FlowClick f, "btnApply", "loan"
    Test_Check "flow loan applied", Data_Count("tblLoans"), n0 + 1
    Test_Check "flow loan disbursed", NzStr(Data_RecordAt("tblLoans", Data_Count("tblLoans"))("Status")), "Active"
    FlowDone f, "loan"

    Test_Step "flow loan screen"
    Set f = VBA.UserForms.Add("frmLoanDisburse")
    If f.Controls("lstLoans").ListCount > 0 Then f.Controls("lstLoans").ListIndex = 0
    FlowClick f, "btnCard", "loan screen"
    FlowDone f, "loan screen"

    Test_Step "flow approvals"
    Set f = VBA.UserForms.Add("frmApprovals")
    If f.Controls("lstItems").ListCount > 0 Then f.Controls("lstItems").ListIndex = 0
    FlowDone f, "approvals"

    Test_Step "flow field collection approval"              ' v2.1.0: a field officer's entry, approved on screen
    sid = Sav_FindAccount(mem, "Compulsory")
    If LenB(sid) > 0 Then
        Set rec = NewDict()
        rec("ReceiptDate") = Date: rec("MemberID") = mem: rec("PayMode") = "Cash"
        Dim fl As New Collection
        fl.Add Rcpt_NewLine("Savings", 25, sid)
        Fa_Submit rec, fl, ROLE_COLLECTOR
        Smoke_Err "flow field submit"
        Set f = VBA.UserForms.Add("frmApprovals")
        For i = 0 To f.Controls("lstItems").ListCount - 1
            ' a click moves the focus row and ticks it; in a multi-select list only the tick raises Change
            If f.Controls("lstItems").List(i, 0) = "COLL" Then f.Controls("lstItems").ListIndex = i: f.Controls("lstItems").Selected(i) = True: Exit For
        Next i
        Test_Check "flow field lines shown", f.Controls("lstLines").ListCount > 0, True
        FlowClick f, "btnApproveAll", "field approve all"
        Test_Check "flow field collections approved", Fa_PendingCount(), 0
        FlowDone f, "field approval"
    End If

    Test_Step "flow transfer"
    Set f = VBA.UserForms.Add("frmTransfer")
    f.Controls("cboTo").Text = "Smoke Officer Two"
    FlowClick f, "btnTransfer", "transfer"
    FlowDone f, "transfer"

    Test_Step "flow salary"
    Set f = VBA.UserForms.Add("frmSalary")
    f.Controls("txtMonth").Text = MonthKey(Date)
    FlowClick f, "btnPrepare", "salary"
    If f.Controls("lstPay").ListCount > 0 Then
        f.Controls("lstPay").ListIndex = f.Controls("lstPay").ListCount - 1
        f.Controls("txtDeduction").Text = "0"
        f.Controls("txtAdvance").Text = "0"
        FlowClick f, "btnPay", "salary"
    End If
    FlowDone f, "salary"

    Test_Step "flow bills"
    Set f = VBA.UserForms.Add("frmBillGenerate")
    f.Controls("txtMonth").Text = MonthKey(DateAdd("m", 1, Date))
    n0 = Data_Count("tblBills")
    FlowClick f, "btnGenerate", "bills"
    Test_Check "flow bills generated", Data_Count("tblBills") > n0, True
    FlowDone f, "bills"

    Test_Step "flow year end"
    Set f = VBA.UserForms.Add("frmYearEnd")
    f.Controls("txtFY").Text = FmtDate(Date)
    FlowClick f, "btnCompute", "year end"
    Test_Check "flow year end computed", f.Controls("lstResult").ListCount > 5, True
    FlowDone f, "year end"

    Test_Step "flow settle"
    Set rec = NewDict()
    rec("NameBn") = "Smoke Leaver": rec("FatherOrHusband") = "Smoke Father": rec("Mobile") = "01799000888"
    rec("AdmissionDate") = Date: rec("NomineeName") = "Smoke Nominee": rec("NomineeSharePct") = 100
    newMem = Mem_Save(rec)
    Smoke_Err "flow settle member"
    Set f = VBA.UserForms.Add("frmSettle")
    f.Setup newMem
    FlowClick f, "btnSettle", "settle"
    Test_Check "flow settle status", NzStr(Mem_Get(newMem)("Status")), "Resigned"
    FlowDone f, "settle"

    Test_Step "flow report picker"
    Set f = VBA.UserForms.Add("frmReportPicker")
    f.Setup "TB"
    FlowClick f, "btnShow", "picker"
    Test_Check "flow picker shows the report", ActiveSheet.CodeName, "rptReport"
    FlowDone f, "picker"
    Set f = VBA.UserForms.Add("frmReportPicker")
    f.Setup "TB"
    FlowClick f, "btnExcel", "picker excel"
    FlowDone f, "picker excel"
    Set f = VBA.UserForms.Add("frmReportPicker")
    f.Setup "TB"
    FlowClick f, "btnPdf", "picker pdf"
    FlowDone f, "picker pdf"

    Test_Step "flow settings"
    Set f = VBA.UserForms.Add("frmSettings")
    FlowClick f, "btnSave", "settings"
    FlowDone f, "settings"

    Test_Step "flow users"
    Set f = VBA.UserForms.Add("frmUsers")
    FlowClick f, "btnNew", "users"
    f.Controls("txtUserName").Text = "smoke_col"
    f.Controls("txtFullName").Text = "Smoke Collector"
    UI_SetComboCode f.Controls("cboRole"), ROLE_COLLECTOR
    n0 = Sec_UserCount()
    FlowClick f, "btnSave", "users"
    Test_Check "flow user created", Sec_UserCount(), n0 + 1
    FlowDone f, "users"
    gUIAuto = vbNo
    On Error GoTo 0
End Sub

'--- session ------------------------------------------------------------------------
' A temporary Admin on a file without users (the build); removed again at the end, so the dev
' build still starts with the sign-up form.
Private Function Smoke_Login() As Boolean
    Dim k As String
    If Sec_Can("SETTINGS") Then Exit Function
    If Sec_UserCount() > 0 Then Exit Function
    Smoke_Login = Sec_SignUp(SMOKE_USER, "Smoke test", "Smoke2026x", "Smoke2026x", k)
End Function

Private Sub Smoke_Logout()
    Dim r As Long, lo As ListObject
    On Error Resume Next
    Sec_Logout
    Set lo = Data_Lo("tblUsers")
    Sheet_Unprotect lo.Parent
    For r = Data_Count("tblUsers") To 1 Step -1            ' the temporary admin and the flow's collector
        If Left$(NzStr(Data_RecordAt("tblUsers", r)("UserName")), 6) = "smoke_" Then lo.ListRows(r).Delete: Data_ClearCache
    Next r
    Data_ClearCache
    Sheet_ProtectLater lo.Parent
    Test_Check "smoke: temporary user removed", Sec_UserCount(), 0
End Sub

'--- error and text checks --------------------------------------------------------------
' After a step run under On Error Resume Next: a VBA run-time error fails the test; a refusal
' raised by the program is counted. Errors reported through ReportError fail too.
Private Sub Smoke_Err(ByVal what As String)
    Dim n As Long, d As String
    n = Err.Number: d = Err.Description
    Err.Clear
    If n = 2110 Then n = 0                    ' SetFocus on a form that is not shown (scripted flows only)
    If n > 0 And n < 65536 Then
        Test_Check "smoke " & what, "error " & n & " " & d, "no run-time error"
    ElseIf n <> 0 Then
        mRefused = mRefused + 1
    End If
    If LenB(gUIErrors) > 0 Then
        Test_Check "smoke " & what & " (reported)", Left$(gUIErrors, 250), ""
        gUIErrors = ""
    End If
    If LenB(gUILog) > 0 Then
        Smoke_CheckText what & " (message)", gUILog
        gUILog = ""
    End If
End Sub

' True when a text shows a raw string key: "[ns.key]" anywhere, or the whole text is a key.
Public Function Smoke_BadText(ByVal s As String) As Boolean
    Dim p As Long, q As Long, inner As String
    s = Trim$(s)
    If LenB(s) = 0 Then Exit Function
    p = InStr(s, "[")
    Do While p > 0
        q = InStr(p + 1, s, "]")
        If q = 0 Then Exit Do
        inner = Mid$(s, p + 1, q - p - 1)
        If InStr(inner, ".") > 1 And InStr(inner, " ") = 0 And Len(inner) < 60 Then
            If inner Like "[a-z]*.*" Then Smoke_BadText = True: Exit Function
        End If
        p = InStr(q + 1, s, "[")
    Loop
    If InStr(s, " ") = 0 And InStr(s, ".") > 1 And Len(s) < 60 Then
        If Lang_Has(s) Then Smoke_BadText = True
    End If
End Function

Private Sub Smoke_CheckText(ByVal what As String, ByVal txt As String)
    Dim ln As Variant, bad As String
    For Each ln In Split(txt, vbLf)
        If Smoke_BadText(CStr(ln)) Then bad = bad & " | " & Left$(CStr(ln), 80)
    Next ln
    If LenB(bad) > 0 Then Test_Check "smoke text " & what, Left$(bad, 250), ""
End Sub

Private Sub Smoke_ScanSheet(ByVal what As String, ByVal sh As Worksheet)
    Dim v As Variant, i As Long, j As Long, bad As String, shp As Shape, s As String
    On Error Resume Next
    v = sh.UsedRange.Value2
    If IsArray(v) Then
        For i = 1 To UBound(v, 1)
            For j = 1 To UBound(v, 2)
                If IsError(v(i, j)) Then
                    bad = bad & " | " & sh.Cells(sh.UsedRange.Row + i - 1, sh.UsedRange.Column + j - 1).Address(False, False) & " #error"
                ElseIf VarType(v(i, j)) = vbString Then
                    If Smoke_BadText(CStr(v(i, j))) Then bad = bad & " | " & Left$(CStr(v(i, j)), 60)
                End If
            Next j
            If Len(bad) > 250 Then Exit For
        Next i
    End If
    For Each shp In sh.Shapes
        s = ""
        s = shp.TextFrame2.TextRange.Text
        If Smoke_BadText(s) Then bad = bad & " | shape " & shp.Name & ": " & Left$(s, 60)
    Next shp
    Err.Clear
    On Error GoTo 0
    If LenB(bad) > 0 Then Test_Check "smoke sheet " & what & " " & sh.CodeName, Left$(bad, 250), ""
End Sub

Private Sub Smoke_ScanForm(ByVal what As String, ByVal f As Object)
    Dim c As Object, s As String, bad As String, i As Long, j As Long
    On Error Resume Next
    For Each c In f.Controls
        s = ""
        s = c.Caption
        If Smoke_BadText(s) Then bad = bad & " | " & c.Name & ": " & Left$(s, 60)
        Select Case TypeName(c)
            Case "ComboBox", "ListBox"
                For i = 0 To c.ListCount - 1
                    For j = 0 To c.ColumnCount - 1
                        s = ""
                        s = CStr(c.List(i, j))
                        If Smoke_BadText(s) Then bad = bad & " | " & c.Name & "(" & i & "): " & Left$(s, 60)
                    Next j
                Next i
            Case "MultiPage"
                For i = 0 To c.Pages.Count - 1
                    If Smoke_BadText(c.Pages(i).Caption) Then bad = bad & " | " & c.Name & " page " & i
                Next i
        End Select
    Next c
    Err.Clear
    On Error GoTo 0
    If LenB(bad) > 0 Then Test_Check "smoke form " & what, Left$(bad, 250), ""
End Sub

'--- data the reports and screens need ---------------------------------------------------
Private Function FirstID(ByVal tbl As String, Optional ByVal col As String = "", Optional ByVal value As String = "") As String
    Dim a As Variant, i As Long, cV As Long, cC As Long
    a = Data_GetAll(tbl)
    If IsEmpty(a) Then Exit Function
    cV = Data_Col(tbl, "IsVoid")
    If LenB(col) > 0 Then cC = Data_Col(tbl, col)
    For i = 1 To UBound(a, 1)
        If cV = 0 Or NzNum(a(i, IIf(cV = 0, 1, cV))) = 0 Then
            If cC = 0 Then
                FirstID = NzStr(a(i, 1)): Exit Function
            ElseIf LenB(value) = 0 Then
                If LenB(NzStr(a(i, cC))) > 0 Then FirstID = NzStr(a(i, 1)): Exit Function
            ElseIf NzStr(a(i, cC)) = value Then
                FirstID = NzStr(a(i, 1)): Exit Function
            End If
        End If
    Next i
End Function

Private Function FirstRef(ByVal kind As String) As String
    Dim a As Variant
    a = App_RefList(kind)
    If IsEmpty(a) Then Exit Function
    FirstRef = NzStr(a(0, 0))
End Function

Private Function FirstListCode(ByVal listName As String) As String
    Dim a As Variant
    a = ListItems(listName)
    If IsEmpty(a) Then Exit Function
    FirstListCode = NzStr(a(0, 0))
End Function

' Partner money, an expense voucher, bills of this month, staff, a closed financial year with
' dividends, an officer and an area - so that every report has rows to print.
Private Sub Smoke_Seed()
    Dim rec As Object, lines As Collection, pid As String, mid_ As String, hdr As Object, yid As String, exp_ As String
    Dim lastFY As Date
    On Error Resume Next
    Setting_Set "PartnersEnabled", "1"
    Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    pid = FirstRef("partner")
    Set rec = NewDict()
    rec("TxnDate") = Date: rec("PartnerID") = pid: rec("TxnType") = "Invest": rec("Amount") = 20000: rec("CashAccount") = Acc_For("CASH")
    Partner_Post rec
    Smoke_Err "seed partner invest"
    rec("TxnType") = "WithdrawCapital": rec("Amount") = 1000
    Partner_Post rec
    Smoke_Err "seed partner capital withdrawal"
    rec("TxnType") = "WithdrawProfit": rec("Amount") = 100
    Partner_Post rec
    Smoke_Err "seed partner profit withdrawal"
    Test_Check "smoke: partner totals after withdrawals", Partner_Totals(pid, Date)("CapitalOut") >= 1000, True
    Err.Clear
    exp_ = FirstRef("expenseacc")
    Set lines = Post_NewLines()
    Post_AddLine lines, exp_, 500, 0
    Post_AddLine lines, Acc_For("CASH"), 0, 500
    Post_Voucher VT_PAYMENT, Date, "Smoke expense", "Test", "", lines
    Smoke_Err "seed expense voucher"
    Bill_Generate MonthKey(Date), DateSerial(Year(Date), Month(Date), 1)
    Smoke_Err "seed bills"
    ' a member admitted in the last financial year, then that year closed with dividends
    lastFY = FYStart(Date) - 1
    Set rec = NewDict()
    rec("NameBn") = "Smoke Member": rec("FatherOrHusband") = "Smoke Father": rec("Mobile") = "01799000777"
    rec("AdmissionDate") = FYStart(lastFY): rec("NomineeName") = "Smoke Nominee": rec("NomineeSharePct") = 100
    mid_ = Mem_Save(rec)
    mSmokeMember = mid_
    Smoke_Err "seed member"
    Set lines = New Collection
    lines.Add Rcpt_NewLine("AdmissionFee", 500, mid_)
    lines.Add Rcpt_NewLine("Share", 5 * Shr_FaceValue(), mid_, 5)
    Set hdr = NewDict(): hdr("ReceiptDate") = FYStart(lastFY) + 10: hdr("MemberID") = mid_: hdr("PayMode") = "Cash"
    Rcpt_Post hdr, lines
    Smoke_Err "seed last-year receipt"
    yid = YE_Post(lastFY, "SMOKE-AGM-1", False)              ' refused (not an error) when already posted
    Smoke_Err "seed year end"
    If LenB(yid) > 0 Then
        YE_PayDividends yid, "Cash", Date, Acc_For("CASH")
        Smoke_Err "seed dividends"
    End If
    Test_Check "smoke: a closed year exists", LenB(FirstRef("yearend")) > 0, True
    On Error GoTo 0
End Sub

'--- record editor: one new record per table, then void ------------------------------------
Private Function RecordTables() As Variant
    RecordTables = Array("tblAreas", "tblUnits", "tblStaff", "tblCommittee", "tblMeetings", "tblResolutions", _
        "tblLoanProducts", "tblBillHeads", "tblAccounts", "tblFunds", "tblHolidays", "tblPeriods", "tblAccountMap", _
        "tblPartners", "tblPartnerTxn", "tblFundAdjust", "tblNominees", "tblPassbooks", "tblStaffAdvance", "tblFollowUp", _
        "tblTargets", "tblRecoveryPeriods", "tblSurveyLog")
End Function

Private Function SampleValue(ByVal tbl As String, ByVal col As String, ByVal kind As String) As Variant
    Select Case tbl & "." & col
        Case "tblAccounts.AccountCode": SampleValue = "9" & Format$(Int(Rnd() * 900) + 100, "000"): Exit Function
        Case "tblLoanProducts.Code", "tblBillHeads.Code": SampleValue = "S" & Format$(Int(Rnd() * 9000) + 1000, "0000"): Exit Function
        Case "tblPeriods.PeriodKey": SampleValue = "2020-01": Exit Function
        Case "tblTargets.ToDate", "tblRecoveryPeriods.ToDate": SampleValue = Date + 30: Exit Function
        Case "tblRecoveryPeriods.TargetAmount": SampleValue = 0: Exit Function          ' zero target: no division
        Case "tblNominees.SharePct": SampleValue = 1: Exit Function
        Case "tblPartnerTxn.Amount", "tblStaffAdvance.Amount": SampleValue = 100: Exit Function
    End Select
    Select Case True
        Case kind = "text": SampleValue = "Smoke " & col
        Case kind = "memo": SampleValue = "Smoke note" & vbLf & "second line"
        Case kind = "date": SampleValue = Date
        Case kind = "money": SampleValue = 100
        Case kind = "num", kind = "int": SampleValue = 1
        Case kind = "pct": SampleValue = 10
        Case kind = "bool": SampleValue = 1
        Case Left$(kind, 5) = "list:": SampleValue = FirstListCode(Mid$(kind, 6))
        Case Left$(kind, 4) = "ref:": SampleValue = FirstRef(Mid$(kind, 5))
        Case kind = "lookup:member": SampleValue = FirstID("tblMembers", "Status", "Active")
        Case kind = "lookup:loan": SampleValue = FirstID("tblLoans", "Status", "Active")
        Case Else: SampleValue = "Smoke"
    End Select
End Function

Private Sub Smoke_Records()
    Dim tbl As Variant, specs As Variant, sp As Variant, p() As String, rec As Object, id As String, old As Object, k As Variant
    On Error Resume Next
    For Each tbl In RecordTables()
        Test_Step "smoke record " & tbl
        specs = App_RecordSpec(CStr(tbl))
        Test_Check "smoke: record spec " & tbl, IsArray(specs), True
        Set rec = NewDict()
        id = ""
        If tbl = "tblAccountMap" Or tbl = "tblFunds" Then            ' fixed rows: save an existing one unchanged
            id = FirstID(CStr(tbl))
            Set old = Data_GetRecord(CStr(tbl), id)
            For Each k In old.Keys: rec(k) = old(k): Next k
        Else
            For Each sp In specs
                p = Split(sp, "|")
                If InStr(p(3), "ro") = 0 Then rec(p(0)) = SampleValue(CStr(tbl), p(0), p(2))
            Next sp
        End If
        id = App_RecordSave(CStr(tbl), id, rec)
        Smoke_Err "record save " & tbl
        If LenB(id) > 0 And App_RecordCanVoid(CStr(tbl)) Then      ' a second record is voided; the first stays for the reports
            If tbl = "tblResolutions" Then rec("ResolutionNo") = "SMK-2"
            id = App_RecordSave(CStr(tbl), "", rec)
            Smoke_Err "record save (2) " & tbl
            If LenB(id) > 0 Then
                App_RecordVoid CStr(tbl), id
                Smoke_Err "record void " & tbl
            End If
        End If
        If tbl = "tblPeriods" Then                                   ' unlock the month again
            rec("IsLocked") = 0
            App_RecordSave "tblPeriods", "", rec
            Smoke_Err "record unlock period"
        End If
    Next tbl
    On Error GoTo 0
End Sub

'--- reports -------------------------------------------------------------------------------
Private Function ReportParams(ByVal params As String, ByVal withFilters As Boolean, ByRef missing As String) As Object
    Dim d As Object, p As Variant, kind As String, v As String
    Set d = NewDict()
    For Each p In Split(params, ",")
        p = Trim$(p)
        If p = "D1" Then
            d("D1") = FYStart(Date) - 400
        ElseIf p = "D2" Then
            d("D2") = Date
        ElseIf Left$(p, 4) = "REF:" Then
            d("REF") = FirstRef(Mid$(p, 5))
            If LenB(d("REF")) = 0 Then missing = missing & " " & p
        ElseIf Left$(p, 5) = "TEXT:" Then
            kind = Mid$(p, 6)
            Select Case kind
                Case "member": v = FirstID("tblMembers", "Status", "Active")
                Case "loan": v = FirstID("tblLoans", "Status", "Active")
                Case "receipt": v = FirstID("tblReceipts")
                Case "voucher": v = FirstID("tblVouchers")
                Case "cert": v = FirstID("tblShareTxn", "CertificateNo")
                Case "month": v = MonthKey(Date)
                Case Else: v = ""
            End Select
            d("TEXT") = v
            If LenB(v) = 0 Then missing = missing & " " & p
        ElseIf Left$(p, 7) = "STATUS:" Then
            d("STATUS") = ""
        ElseIf Left$(p, 4) = "OPT:" Then
            If withFilters Then d("OPT_" & Mid$(p, 5)) = FirstRef(Mid$(p, 5)) Else d("OPT_" & Mid$(p, 5)) = ""
        End If
    Next p
    Set ReportParams = d
End Function

Private Sub Smoke_Reports(ByVal tag As String)
    Dim cat As Variant, i As Long, code As String, d As Object, missing As String, pass As Long, k As Variant
    On Error Resume Next
    cat = App_ReportCatalog()
    For i = 0 To UBound(cat, 1)
        code = NzStr(cat(i, 0))
        If code <> "AGMPACK" Or tag = "COLONY/bn" Then           ' the AGM pack writes six PDFs: once is enough
            For pass = 1 To IIf((tag = "COLONY/bn" Or tag = "MFI/en") And (InStr(cat(i, 2), "OPT:") > 0 Or InStr(cat(i, 2), "STATUS:") > 0), 2, 1)
                missing = ""
                Test_Step "smoke report " & tag & " " & code & " pass " & pass
                Set d = ReportParams(NzStr(cat(i, 2)), pass = 2, missing)
                If pass = 2 And InStr(cat(i, 2), "STATUS:") > 0 Then d("STATUS") = FirstListCode(Mid$(cat(i, 2), InStr(cat(i, 2), "STATUS:") + 7))
                If LenB(missing) > 0 Then
                    Test_Check "smoke report " & tag & " " & code & " needs data", Trim$(missing), ""
                Else
                    App_RunReport code, d
                    Smoke_Err "report " & tag & " " & code & IIf(pass = 2, " (filtered)", "")
                    Smoke_ScanSheet "report " & tag & " " & code, ActiveSheet
                    mReports = mReports + 1
                End If
            Next pass
        End If
    Next i
    R_AuditLog FYStart(Date), Date
    Smoke_Err "report " & tag & " audit"
    Smoke_ScanSheet "report " & tag & " audit", ActiveSheet
    R_Users
    Smoke_Err "report " & tag & " users"
    Smoke_ScanSheet "report " & tag & " users", ActiveSheet
    R_Diagnostics
    Smoke_Err "report " & tag & " diagnostics"
    Smoke_ScanSheet "report " & tag & " diagnostics", ActiveSheet
    R_Dashboard Date
    Smoke_Err "report " & tag & " full dashboard"
    Smoke_ScanSheet "report " & tag & " full dashboard", ActiveSheet
    On Error GoTo 0
End Sub

'--- forms -----------------------------------------------------------------------------------
Private Sub Smoke_Forms(ByVal tag As String)
    Dim nm As Variant, f As Object, mem As String, tbl As Variant, i As Long, lst As Object
    On Error Resume Next
    mem = FirstID("tblMembers", "Status", "Active")
    For Each nm In Array("frmLicense", "frmLogin", "frmPassword", "frmReportPicker", "frmSettings", "frmSignUp", "frmUsers", _
                         "frmMsg", "frmApprovals", "frmBillGenerate", "frmCollect", "frmLoanApply", "frmLoanDisburse", "frmMember", _
                         "frmSalary", "frmSavings", "frmSettle", "frmShare", "frmTransfer", "frmVoucher", "frmYearEnd", _
                         "frmCashBankTransfer", "frmCloudBackup")
        Set f = Nothing
        Test_Step "smoke form " & tag & " " & nm
        Set f = VBA.UserForms.Add(CStr(nm))
        Smoke_Err "form load " & tag & " " & nm
        If Not f Is Nothing Then
            Select Case nm
                Case "frmMsg": f.Setup "Smoke", MSG_QUESTION, "YESNO", "Smoke"
                Case "frmPassword": f.Setup "change", False
                Case "frmMember": f.Setup mem, False
                Case "frmCollect": f.Preset mem
                Case "frmSettle": f.Setup mem
                Case "frmReportPicker"
                    f.Setup ""
                    Set lst = f.Controls("lstReports")
                    For i = 0 To lst.ListCount - 1
                        lst.ListIndex = i                            ' fires the Click event: parameter boxes
                        Smoke_Err "picker " & tag & " " & lst.List(i, 0)
                    Next i
            End Select
            Smoke_Err "form setup " & tag & " " & nm
            Smoke_ScanForm tag & " " & nm, f
            Unload f
            Smoke_Err "form unload " & tag & " " & nm
            mForms = mForms + 1
        End If
    Next nm
    If tag = "COLONY/bn" Then Smoke_PasswordRecover tag
    For Each tbl In RecordTables()
        Set f = Nothing
        Test_Step "smoke record form " & tag & " " & tbl
        Set f = VBA.UserForms.Add("frmRecord")
        f.Setup CStr(tbl), ""
        Smoke_Err "record form " & tag & " " & tbl
        Smoke_ScanForm tag & " frmRecord " & tbl, f
        Unload f
        Set f = VBA.UserForms.Add("frmRecord")
        f.Setup CStr(tbl), FirstID(CStr(tbl))
        Smoke_Err "record form (edit) " & tag & " " & tbl
        Unload f
        mForms = mForms + 1
    Next tbl
    On Error GoTo 0
End Sub

' Ribbon buttons that do not open a modal form: run through Run_Action as a click would.
Private Sub Smoke_Actions()
    Dim id As Variant
    On Error Resume Next
    For Each id In Array("btnHome", "btnGuide", "btnLang", "btnLang", "btnDiagnostics", "btnDashboard", "btnBackup", "btnExport")
        Test_Step "smoke ribbon " & id
        Run_Action CStr(id)
        Smoke_Err "ribbon " & id
        Smoke_ScanSheet "ribbon " & id, ActiveSheet
    Next id
    On Error GoTo 0
End Sub

Private Sub Smoke_PasswordRecover(ByVal tag As String)
    Dim f As Object
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmPassword")
    f.Setup "recover", False
    Smoke_Err "form " & tag & " frmPassword recover"
    Smoke_ScanForm tag & " frmPassword recover", f
    Unload f
    On Error GoTo 0
End Sub

'--- home ------------------------------------------------------------------------------------
Private Sub Smoke_Home(ByVal tag As String)
    Dim sh As Worksheet, v As Variant
    On Error Resume Next
    Home_Refresh
    Smoke_Err "home " & tag
    App_DashboardRefresh
    Smoke_Err "dashboard " & tag
    Smoke_ScanSheet "home " & tag, WS("shHome")
    v = Diag_Run()
    Smoke_Err "diagnostics " & tag
    For Each sh In ThisWorkbook.Worksheets
        If sh.Visible = xlSheetVisible And sh.CodeName <> "rptReport" Then
            If Smoke_BadText(sh.Name) Then Test_Check "smoke tab " & tag, sh.Name, "a translated tab name"
            If sh.CodeName Like "ds*" Or sh.CodeName Like "cf*" Then Smoke_ScanSheet "data " & tag, sh
        End If
    Next sh
    On Error GoTo 0
End Sub
