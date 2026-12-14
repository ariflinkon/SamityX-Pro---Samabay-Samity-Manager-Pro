Attribute VB_Name = "modPosting"
'===============================================================================
' modPosting - the double-entry engine. Every financial action in every module
' ends here. A voucher is written only if:
'   * the date is valid and its month is not locked (tblPeriods),
'   * there are at least two lines, each with exactly one of Debit/Credit > 0,
'   * every account exists and is active,
'   * total Debit = total Credit to the paisa (Currency arithmetic),
'   * a Contra voucher touches cash/bank accounts only.
' Nothing is deleted: Post_Reverse writes a mirror voucher and marks the
' original IsVoid = 1 (ReversalOf links them). Ledgers include both, so they net.
'===============================================================================
Option Explicit

Public Const VT_RECEIPT As String = "Receipt"
Public Const VT_PAYMENT As String = "Payment"
Public Const VT_JOURNAL As String = "Journal"
Public Const VT_CONTRA As String = "Contra"

Private mAcc As Object          ' AccountCode -> Array(Name_bn, Name_en, AccType, IsCashOrBank, IsActive, OpeningDr, OpeningCr)
Private mMap As Object          ' MapKey -> AccountCode (tblAccountMap)

Public Sub Post_ClearCache()
    Set mAcc = Nothing
    Set mMap = Nothing
End Sub

'--- Account roles (tblAccountMap) ------------------------------------------------
' The program never names an account number. It asks for a role ("LOAN_PRINCIPAL") and
' tblAccountMap says which account plays it; a society can point a role at its own account.
Private Sub LoadMap()
    Dim a As Variant, i As Long, cK As Long, cA As Long, cV As Long
    Set mMap = NewDict()
    mMap.CompareMode = vbTextCompare
    a = Data_GetAll("tblAccountMap")
    If IsEmpty(a) Then Exit Sub
    cK = Data_Col("tblAccountMap", "MapKey"): cA = Data_Col("tblAccountMap", "AccountCode")
    cV = Data_Col("tblAccountMap", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And LenB(NzStr(a(i, cK))) > 0 Then mMap(NzStr(a(i, cK))) = NzStr(a(i, cA))
    Next i
End Sub

' Account code for a role; raises a clear message when the role is not set up.
Public Function Acc_For(ByVal roleKey As String) As String
    If mMap Is Nothing Then LoadMap
    If mMap.Exists(roleKey) Then Acc_For = mMap(roleKey)
    If LenB(Acc_For) = 0 Then Err.Raise vbObjectError + 2120, "Acc_For", TF("post.err.maprole", roleKey)
End Function

' Same, but "" instead of an error (optional roles).
Public Function Acc_ForOpt(ByVal roleKey As String) As String
    If mMap Is Nothing Then LoadMap
    If mMap.Exists(roleKey) Then Acc_ForOpt = mMap(roleKey)
End Function

' Roles whose account is missing or inactive (data check and Settings).
Public Function Acc_MapProblems() As String
    Dim k As Variant
    If mMap Is Nothing Then LoadMap
    For Each k In mMap.Keys
        If Not Acc_Exists(CStr(mMap(k))) Then Acc_MapProblems = Acc_MapProblems & k & "=" & mMap(k) & " "
    Next k
    Acc_MapProblems = Trim$(Acc_MapProblems)
End Function

'--- Accounts ------------------------------------------------------------------
Private Sub LoadAccounts()
    Dim a As Variant, i As Long, cC As Long
    Set mAcc = NewDict()
    a = Data_GetAll("tblAccounts")
    If IsEmpty(a) Then Exit Sub
    cC = Data_Col("tblAccounts", "AccountCode")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblAccounts", "IsVoid"))) = 0 Then
            mAcc(NzStr(a(i, cC))) = Array(NzStr(a(i, Data_Col("tblAccounts", "Name_bn"))), _
                NzStr(a(i, Data_Col("tblAccounts", "Name_en"))), NzStr(a(i, Data_Col("tblAccounts", "AccType"))), _
                NzNum(a(i, Data_Col("tblAccounts", "IsCashOrBank"))), NzNum(a(i, Data_Col("tblAccounts", "IsActive"))), _
                NzNum(a(i, Data_Col("tblAccounts", "OpeningDr"))), NzNum(a(i, Data_Col("tblAccounts", "OpeningCr"))))
        End If
    Next i
End Sub

Public Function Acc_Exists(ByVal code As String) As Boolean
    If mAcc Is Nothing Then LoadAccounts
    Acc_Exists = mAcc.Exists(code)
End Function

Public Function Acc_Name(ByVal code As String) As String
    If mAcc Is Nothing Then LoadAccounts
    If Not mAcc.Exists(code) Then Acc_Name = code: Exit Function
    If Lang_Current() = "en" Then Acc_Name = mAcc(code)(1) Else Acc_Name = mAcc(code)(0)
    If LenB(Acc_Name) = 0 Then Acc_Name = mAcc(code)(0)
End Function

Public Function Acc_Type(ByVal code As String) As String
    If mAcc Is Nothing Then LoadAccounts
    If mAcc.Exists(code) Then Acc_Type = mAcc(code)(2)
End Function

Public Function Acc_IsCashBank(ByVal code As String) As Boolean
    If mAcc Is Nothing Then LoadAccounts
    If mAcc.Exists(code) Then Acc_IsCashBank = (mAcc(code)(3) <> 0)
End Function

Public Function Acc_IsActive(ByVal code As String) As Boolean
    If mAcc Is Nothing Then LoadAccounts
    If mAcc.Exists(code) Then Acc_IsActive = (mAcc(code)(4) <> 0)
End Function

Public Function Acc_Opening(ByVal code As String) As Currency
    If mAcc Is Nothing Then LoadAccounts
    If mAcc.Exists(code) Then Acc_Opening = CCur(mAcc(code)(5)) - CCur(mAcc(code)(6))
End Function

' 2-column list (code, "code - name") of active accounts; filter: "" all, "CASHBANK", "NONCASH", or an AccType
Public Function Acc_List(Optional ByVal flt As String = "") As Variant
    Dim k As Variant, n As Long, r() As Variant, ok As Boolean
    If mAcc Is Nothing Then LoadAccounts
    If mAcc.Count = 0 Then Exit Function
    ReDim r(0 To mAcc.Count - 1, 0 To 1)
    For Each k In mAcc.Keys
        If mAcc(k)(4) <> 0 Then
            Select Case UCase$(flt)
                Case "": ok = True
                Case "CASHBANK": ok = (mAcc(k)(3) <> 0)
                Case "NONCASH": ok = (mAcc(k)(3) = 0)
                Case Else: ok = (StrComp(mAcc(k)(2), flt, vbTextCompare) = 0)
            End Select
            If ok Then
                r(n, 0) = CStr(k): r(n, 1) = CStr(k) & " - " & Acc_Name(CStr(k))
                n = n + 1
            End If
        End If
    Next k
    If n = 0 Then Exit Function
    Dim outA() As Variant, i As Long
    ReDim outA(0 To n - 1, 0 To 1)
    For i = 0 To n - 1: outA(i, 0) = r(i, 0): outA(i, 1) = r(i, 1): Next i
    Acc_List = outA
End Function

' Cash/bank account for a payment mode
Public Function PayModeAccount(ByVal payMode As String) As String
    Select Case LCase$(payMode)
        Case "bank", "bkash", "nagad", "rocket": PayModeAccount = Acc_ForOpt(UCase$(payMode))
    End Select
    If LenB(PayModeAccount) = 0 Then PayModeAccount = Acc_For("CASH")
End Function

'--- Periods -------------------------------------------------------------------
Public Function Post_IsLocked(ByVal d As Date) As Boolean
    Dim r As Long
    r = Data_FindRow("tblPeriods", "PeriodKey", MonthKey(d))
    If r = 0 Then Exit Function
    Post_IsLocked = (NzNum(Data_Lo("tblPeriods").DataBodyRange.Cells(r, Data_Col("tblPeriods", "IsLocked")).Value2) <> 0)
End Function

Public Sub Post_SetLock(ByVal periodKey As String, ByVal locked As Boolean)
    Dim r As Long, d As Object, id As String
    If Not locked And Not Sec_Can("UNLOCK") Then Err.Raise vbObjectError + 2101, , T("post.err.unlockadmin")
    Set d = NewDict()
    d("IsLocked") = IIf(locked, 1, 0)
    d("LockedBy") = Sec_UserName()
    d("LockedAt") = CDbl(Now)
    r = Data_FindRow("tblPeriods", "PeriodKey", periodKey)
    If r = 0 Then
        d("PeriodKey") = periodKey
        Data_Add "tblPeriods", d
    Else
        id = NzStr(Data_Lo("tblPeriods").DataBodyRange.Cells(r, 1).Value2)
        Data_Update "tblPeriods", id, d
    End If
    Audit_Log IIf(locked, "LOCK", "UNLOCK"), "Period", periodKey
End Sub

' Back-date permission per role (Settings: BackDateDaysAccountant / BackDateDaysCollector).
' Admin, the build and the tests (no user logged in) are not limited. -1 = no limit.
Public Function Post_BackDateDays() As Long
    Select Case Sec_Role()
        Case ROLE_ACCOUNTANT: Post_BackDateDays = CLng(Val(Setting_Get("BackDateDaysAccountant", "-1")))
        Case ROLE_COLLECTOR: Post_BackDateDays = CLng(Val(Setting_Get("BackDateDaysCollector", "-1")))
        Case Else: Post_BackDateDays = -1
    End Select
End Function

Public Function Post_BackDateOK(ByVal d As Date) As Boolean
    Dim n As Long
    n = Post_BackDateDays()
    Post_BackDateOK = (n < 0) Or (CLng(d) >= CLng(Date) - n)
End Function

'--- Building and posting vouchers -----------------------------------------------
Public Function Post_NewLines() As Collection
    Set Post_NewLines = New Collection
End Function

Public Sub Post_AddLine(ByVal lines As Collection, ByVal accountCode As String, ByVal debit As Double, _
                        ByVal credit As Double, Optional ByVal memberID As String = "", _
                        Optional ByVal slType As String = "", Optional ByVal slID As String = "", _
                        Optional ByVal narration As String = "")
    Dim d As Object
    Set d = NewDict()
    d("AccountCode") = accountCode
    d("Debit") = RoundHalfUp(debit, 2)
    d("Credit") = RoundHalfUp(credit, 2)
    d("MemberID") = memberID
    d("SubLedgerType") = slType
    d("SubLedgerID") = slID
    d("LineNarration") = narration
    lines.Add d
End Sub

' Raises an error (message from tblLang) when something is wrong; returns "" when valid.
Public Function Post_Validate(ByVal vType As String, ByVal vDate As Variant, ByVal lines As Collection) As String
    Dim d As Object, dr As Currency, cr As Currency, nonCash As Boolean
    If Not IsDateValue(vDate) Then Post_Validate = T("post.err.date"): Exit Function
    If CDate(vDate) < DateSerial(2000, 1, 1) Or CDate(vDate) > Date + 1 Then Post_Validate = T("post.err.date"): Exit Function
    If Post_IsLocked(CDate(vDate)) Then Post_Validate = TF("post.err.locked", MonthKey(CDate(vDate))): Exit Function
    If Not Post_BackDateOK(CDate(vDate)) Then Post_Validate = TF("post.err.backdate", Post_BackDateDays()): Exit Function
    Select Case vType
        Case VT_RECEIPT, VT_PAYMENT, VT_JOURNAL, VT_CONTRA
        Case Else: Post_Validate = T("post.err.type"): Exit Function
    End Select
    If lines Is Nothing Then Post_Validate = T("post.err.lines"): Exit Function
    If lines.Count < 2 Then Post_Validate = T("post.err.lines"): Exit Function
    For Each d In lines
        If Not Acc_Exists(NzStr(d("AccountCode"))) Then Post_Validate = TF("post.err.account", d("AccountCode")): Exit Function
        If Not Acc_IsActive(NzStr(d("AccountCode"))) Then Post_Validate = TF("post.err.inactive", d("AccountCode")): Exit Function
        If d("Debit") < 0 Or d("Credit") < 0 Then Post_Validate = T("post.err.negative"): Exit Function
        If (d("Debit") > 0) = (d("Credit") > 0) Then Post_Validate = T("post.err.drcr"): Exit Function
        dr = dr + CCur(d("Debit"))
        cr = cr + CCur(d("Credit"))
        If Not Acc_IsCashBank(NzStr(d("AccountCode"))) Then nonCash = True
    Next d
    If dr <> cr Then Post_Validate = TF("post.err.unbalanced", FmtMoney(dr), FmtMoney(cr)): Exit Function
    If dr = 0 Then Post_Validate = T("post.err.zero"): Exit Function
    If vType = VT_CONTRA And nonCash Then Post_Validate = T("post.err.contra")
End Function

' Writes a balanced voucher; returns VoucherID. Raises on any validation error.
Public Function Post_Voucher(ByVal vType As String, ByVal vDate As Date, ByVal narration As String, _
                             ByVal srcModule As String, ByVal srcID As String, ByVal lines As Collection, _
                             Optional ByVal reversalOf As String = "") As String
    Dim msg As String, h As Object, vid As String, d As Object, tot As Currency, prefix As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2100, "Post_Voucher", T("post.err.licence")
    msg = Post_Validate(vType, vDate, lines)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2102, "Post_Voucher", msg
    For Each d In lines: tot = tot + CCur(d("Debit")): Next d
    Select Case vType
        Case VT_RECEIPT: prefix = "RV-"
        Case VT_PAYMENT: prefix = "PV-"
        Case VT_CONTRA: prefix = "CV-"
        Case Else: prefix = "JV-"
    End Select
    vid = Data_NextID("tblVouchers")
    Set h = NewDict()
    h("VoucherID") = vid
    h("VoucherNo") = prefix & Seq_Next("DOC.VoucherNo")
    h("VoucherDate") = vDate
    h("VoucherType") = vType
    h("Narration") = Left$(narration, 250)
    h("SourceModule") = srcModule
    h("SourceID") = srcID
    h("TotalDebit") = CDbl(tot)
    h("TotalCredit") = CDbl(tot)
    h("ReversalOf") = reversalOf
    h("IsPosted") = 1
    For Each d In lines
        d("VoucherID") = vid
        d("VoucherDate") = vDate
    Next d
    Data_AddMany "tblVoucherLines", lines
    Data_Add "tblVouchers", h
    Audit_Log "CREATE", "Voucher", vid, h("VoucherNo") & " " & vType & " " & CStr(CDbl(tot))
    Post_Voucher = vid
End Function

' Mirror voucher dated reversalDate (default today); original marked void.
Public Function Post_Reverse(ByVal voucherID As String, ByVal reason As String, _
                             Optional ByVal reversalDate As Variant) As String
    Dim h As Object, a As Variant, i As Long, lines As Collection, newID As String
    Dim cA As Long, cD As Long, cC As Long, cM As Long, cT As Long, cS As Long, cN As Long
    Set h = Data_GetRecord("tblVouchers", voucherID)
    If h Is Nothing Then Err.Raise vbObjectError + 2103, , TF("post.err.novoucher", voucherID)
    If NzNum(h("IsVoid")) <> 0 Then Err.Raise vbObjectError + 2104, , T("post.err.alreadyvoid")
    If LenB(NzStr(h("ReversalOf"))) > 0 Then Err.Raise vbObjectError + 2105, , T("post.err.isreversal")
    If IsMissing(reversalDate) Then reversalDate = Date
    a = Data_Select("tblVoucherLines", "VoucherID", voucherID, True)
    If IsEmpty(a) Then Err.Raise vbObjectError + 2106, , TF("post.err.novoucher", voucherID)
    cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "Debit")
    cC = Data_Col("tblVoucherLines", "Credit"): cM = Data_Col("tblVoucherLines", "MemberID")
    cT = Data_Col("tblVoucherLines", "SubLedgerType"): cS = Data_Col("tblVoucherLines", "SubLedgerID")
    cN = Data_Col("tblVoucherLines", "LineNarration")
    Set lines = Post_NewLines()
    For i = 1 To UBound(a, 1)
        Post_AddLine lines, NzStr(a(i, cA)), NzNum(a(i, cC)), NzNum(a(i, cD)), NzStr(a(i, cM)), _
            NzStr(a(i, cT)), NzStr(a(i, cS)), NzStr(a(i, cN))
    Next i
    newID = Post_Voucher(NzStr(h("VoucherType")), CDate(reversalDate), _
        TF("post.reversalof", NzStr(h("VoucherNo")), reason), NzStr(h("SourceModule")), NzStr(h("SourceID")), lines, voucherID)
    Data_Void "tblVouchers", voucherID
    Audit_Log "VOID", "Voucher", voucherID, "reversed by " & newID & ": " & reason
    Post_Reverse = newID
End Function

' v2.1.0: money moved between two cash / bank / mobile wallet accounts (deposit cash in the bank,
' withdraw from the bank, bKash to cash ...). One Contra voucher (CV-): Dr the destination, Cr the
' source, SourceModule "CashTransfer" (reversed from the voucher screen like any voucher). No income
' or expense is touched, so only the cash book, bank book and the cash / bank figures change.
' Raises with a clear message when something is wrong; returns the VoucherID.
Public Function Post_CashBankTransfer(ByVal fromAcc As String, ByVal toAcc As String, ByVal d As Date, _
                                      ByVal amount As Double, Optional ByVal refNo As String = "", _
                                      Optional ByVal note As String = "") As String
    Dim msg As String, lines As Collection, narr As String
    msg = Post_TransferProblem(fromAcc, toAcc, d, amount)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2130, "Post_CashBankTransfer", msg
    amount = RoundHalfUp(amount, 2)
    narr = TF("ctr.narr", Acc_Name(fromAcc), Acc_Name(toAcc))
    If LenB(Trim$(refNo)) > 0 Then narr = narr & " | " & T("ctr.ref") & ": " & Trim$(refNo)
    If LenB(Trim$(note)) > 0 Then narr = narr & " | " & Trim$(note)
    Set lines = Post_NewLines()
    Post_AddLine lines, toAcc, amount, 0, "", "", "", Trim$(refNo)
    Post_AddLine lines, fromAcc, 0, amount, "", "", "", Trim$(refNo)
    Post_CashBankTransfer = Post_Voucher(VT_CONTRA, d, narr, "CashTransfer", "", lines)
End Function

' "" when the transfer may be posted, else the reason (also used by the form before it asks).
Public Function Post_TransferProblem(ByVal fromAcc As String, ByVal toAcc As String, ByVal d As Date, _
                                     ByVal amount As Double) As String
    If LenB(fromAcc) = 0 Or LenB(toAcc) = 0 Then Post_TransferProblem = T("ctr.err.pick"): Exit Function
    If fromAcc = toAcc Then Post_TransferProblem = T("ctr.err.same"): Exit Function
    If Not Acc_Exists(fromAcc) Then Post_TransferProblem = TF("post.err.account", fromAcc): Exit Function
    If Not Acc_Exists(toAcc) Then Post_TransferProblem = TF("post.err.account", toAcc): Exit Function
    If Not Acc_IsActive(fromAcc) Then Post_TransferProblem = TF("post.err.inactive", fromAcc): Exit Function
    If Not Acc_IsActive(toAcc) Then Post_TransferProblem = TF("post.err.inactive", toAcc): Exit Function
    If Not Acc_IsCashBank(fromAcc) Or Not Acc_IsCashBank(toAcc) Then Post_TransferProblem = T("post.err.contra"): Exit Function
    If RoundHalfUp(amount, 2) <= 0 Then Post_TransferProblem = T("ctr.err.amount"): Exit Function
    If Post_IsLocked(d) Then Post_TransferProblem = TF("post.err.locked", MonthKey(d)): Exit Function
End Function

'--- Balances ------------------------------------------------------------------
' Net balance (Dr - Cr, opening included) of an account up to and including asOf.
' fromDate given: only movements from fromDate (no opening).
Public Function Acc_Balance(ByVal code As String, ByVal asOf As Date, Optional ByVal fromDate As Variant) As Currency
    Dim a As Variant, i As Long, cA As Long, cD As Long, cDr As Long, cCr As Long, b As Currency, d As Double
    Dim useFrom As Boolean, f As Double
    useFrom = Not IsMissing(fromDate)
    If useFrom Then f = CDbl(CDate(fromDate)) Else b = Acc_Opening(code)
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
        For i = 1 To UBound(a, 1)
            If a(i, cA) = code Then
                d = NzNum(a(i, cD))
                If d <= CDbl(asOf) And (Not useFrom Or d >= f) Then
                    b = b + CCur(NzNum(a(i, cDr))) - CCur(NzNum(a(i, cCr)))
                End If
            End If
        Next i
    End If
    Acc_Balance = b
End Function

' Trial balance as of a date: 2D array rows (code, name, type, debit balance, credit balance).
' Totals returned in totDr / totCr.
Public Function Post_TrialBalance(ByVal asOf As Date, ByRef totDr As Currency, ByRef totCr As Currency) As Variant
    Dim bal As Object, a As Variant, i As Long, cA As Long, cD As Long, cDr As Long, cCr As Long, k As Variant
    Dim codes() As String, n As Long, r() As Variant, b As Currency, j As Long, tmp As String
    If mAcc Is Nothing Then LoadAccounts
    Set bal = NewDict()
    For Each k In mAcc.Keys
        bal(k) = Acc_Opening(CStr(k))
    Next k
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, cD)) <= CDbl(asOf) Then
                k = NzStr(a(i, cA))
                bal(k) = bal(k) + CCur(NzNum(a(i, cDr))) - CCur(NzNum(a(i, cCr)))
            End If
        Next i
    End If
    ReDim codes(1 To bal.Count)
    For Each k In bal.Keys
        If bal(k) <> 0 Then n = n + 1: codes(n) = CStr(k)
    Next k
    totDr = 0: totCr = 0
    If n = 0 Then Exit Function
    For i = 2 To n                                          ' sort by account code
        For j = i To 2 Step -1
            If codes(j) >= codes(j - 1) Then Exit For
            tmp = codes(j): codes(j) = codes(j - 1): codes(j - 1) = tmp
        Next j
    Next i
    ReDim r(1 To n, 1 To 5)
    For i = 1 To n
        b = bal(codes(i))
        r(i, 1) = codes(i): r(i, 2) = Acc_Name(codes(i)): r(i, 3) = Acc_Type(codes(i))
        If b > 0 Then r(i, 4) = CDbl(b): totDr = totDr + b Else r(i, 5) = CDbl(-b): totCr = totCr - b
    Next i
    Post_TrialBalance = r
End Function
