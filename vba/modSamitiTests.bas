Attribute VB_Name = "modSamitiTests"
'===============================================================================
' modSamitiTests - DEV BUILD ONLY. Product tests called by the kit's Tests_RunAll.
' Pure maths always runs. Posting scenarios need a writable licence: activate the
' dev build once with a trial key (the activation is kept per Windows user, so
' later dev builds stay activated). Perf_Run is started by hand (Alt+F8).
'===============================================================================
Option Explicit

Public Sub App_RunTests()
    Test_Schedules
    Test_ScheduleV18
    Test_S34
    Test_Dashboard
    Test_AccountMap
    Test_FdrMath
    If Lic_CanWrite() Then
        Test_Postings
        Test_Acceptance
        Test_LoanParties
        Test_Fdr
        Test_Easy
        Test_CashTransfer                          ' v2.1.0
        Test_FieldApproval                         ' v2.1.0
        Test_HomeV22                               ' v2.2.0
        Test_Step "labels"
        Test_LabelsFor "tblReceiptLines", "LineType", "rcpt.lt."
        Test_LabelsFor "tblSavingsTxn", "TxnType", "rpt.tt."
        Smoke_Run                                  ' every report, record table and form (modSamitiSmokeTests)
        Test_Step "protect flush"
        Data_FlushProtect
        Test_Check "data sheets protected again after flush", WS("dsReceipts").ProtectContents And WS("dsLedger").ProtectContents, True
    Else
        Test_Check "posting tests (activate a trial key to run them)", "skipped", "skipped"
    End If
End Sub

' Dashboard charts: bound to the hidden columns and allowed to plot them (they were drawn empty).
Private Sub Test_Dashboard()
    Dim co As ChartObject
    Test_Step "dashboard"
    Dash_Refresh
    Set co = WS("shHome").ChartObjects("chtCollect")
    Test_Check "collection chart plots hidden data", co.Chart.PlotVisibleOnly, False
    Test_Check "collection chart series", co.Chart.SeriesCollection.Count, 2
    Test_Check "collection chart months", UBound(co.Chart.SeriesCollection(1).XValues), 12
    Set co = WS("shHome").ChartObjects("chtAgeing")
    Test_Check "ageing chart plots hidden data", co.Chart.PlotVisibleOnly, False
    Test_Check "ageing chart buckets", UBound(co.Chart.SeriesCollection(1).XValues), 5
    Test_Check "chart title follows language", InStr(1, WS("shHome").Shapes("dash_ch2_hdr").TextFrame2.TextRange.Text, T("dash.chart2")) > 0, True
    Test_Check "six charts", WS("shHome").ChartObjects.Count, 6
    Test_Check "growth chart months", UBound(WS("shHome").ChartObjects("chtGrowth").Chart.SeriesCollection(1).XValues), 12
    Test_Check "no big action buttons", HasShapeOnHome("act_btnCollect"), False
    Test_Check "due table title", WS("shHome").Shapes("dash_due_hdr").Visible, msoTrue
    Test_Check "month label is text", VarType(WS("shHome").Range("AA2").Value2), vbString
    Test_Check "kpi cards", WS("shHome").Shapes("kpi_members").Width > 100, True
End Sub

Private Function HasShapeOnHome(ByVal nm As String) As Boolean
    Dim shp As Shape
    On Error Resume Next
    Set shp = WS("shHome").Shapes(nm)
    HasShapeOnHome = Not shp Is Nothing
End Function

' Every value the postings wrote into a coded column has a language string (no "[key]" on prints).
Private Sub Test_LabelsFor(ByVal tbl As String, ByVal col As String, ByVal prefix As String)
    Dim a As Variant, i As Long, c As Long, seen As Object, k As String, missing As String
    a = Data_GetAll(tbl)
    If IsEmpty(a) Then Exit Sub
    c = Data_Col(tbl, col)
    Set seen = NewDict()
    For i = 1 To UBound(a, 1)
        k = NzStr(a(i, c))
        If LenB(k) > 0 And Not seen.Exists(k) Then
            seen(k) = 1
            If Left$(T(prefix & k), 1) = "[" Then missing = missing & " " & prefix & k
        End If
    Next i
    Test_Check "labels for " & tbl & "." & col, Trim$(missing), ""
End Sub

Private Sub Test_Schedules()
    Dim s As Variant, k As Long, sp As Double, ss As Double
    s = Loan_BuildSchedule(12000, 12, 12, "Flat", "Monthly", DateSerial(2026, 1, 10))
    For k = 1 To 12: sp = sp + s(k, 3): ss = ss + s(k, 4): Next k
    Test_Check "flat sc total", ss, 1440
    Test_Check "flat principal total", sp, 12000
    Test_Check "flat inst 1", s(1, 3) & "/" & s(1, 4), "1000/120"
    s = Loan_BuildSchedule(10000, 11, 7, "Flat", "Monthly", DateSerial(2026, 1, 10))
    Test_Check "flat2 inst 1", s(1, 3) & "/" & s(1, 4), "1428/92"
    Test_Check "flat2 last absorbs", s(7, 3) & "/" & s(7, 4), "1432/90"
    s = Loan_BuildSchedule(46000, 12, 46, "Flat", "Weekly", DateSerial(2026, 1, 10))
    sp = 0: ss = 0
    For k = 1 To 46: sp = sp + s(k, 3): ss = ss + s(k, 4): Next k
    Test_Check "weekly sc total", ss, 4883
    Test_Check "weekly principal total", sp, 46000
    s = Loan_BuildSchedule(10000, 12, 12, "Declining", "Monthly", DateSerial(2026, 1, 10))
    Test_Check "declining inst 1", s(1, 3) & "/" & s(1, 4), "788/100"
    sp = 0
    For k = 1 To 12: sp = sp + s(k, 3): Next k
    Test_Check "declining principal total", RoundHalfUp(sp, 2), 10000
    ' due dates never fall on the weekly holiday
    Setting_Set "WeeklyHoliday", "Fri"
    s = Loan_BuildSchedule(5000, 12, 10, "Flat", "Weekly", DateSerial(2026, 1, 9))          ' 9 Jan 2026 = Friday
    Test_Check "skips Friday", Weekday(s(1, 2)) <> vbFriday, True
    Test_Check "dates ascending", s(2, 2) > s(1, 2), True
End Sub

' v1.8.0 schedule options: rate for the whole term, savings column, off-days, collection days,
' weekly weekday and monthly date.
Private Sub Test_ScheduleV18()
    Dim s As Variant, k As Long, ok As Boolean, d As Date
    Test_Step "schedule v1.8"
    s = Loan_BuildSchedule(10000, 10, 10, "Flat", "Monthly", DateSerial(2026, 1, 10), "Term", "", 50)
    Test_Check "term flat 10% / 10: instalment 1", s(1, 3) & "/" & s(1, 4) & "/" & s(1, 5), "1000/100/50"
    Test_Check "term flat 10% / 10: last", s(10, 3) & "/" & s(10, 4), "1000/100"
    s = Loan_BuildSchedule(10000, 10, 10, "Flat", "Weekly", DateSerial(2026, 1, 10), "Term")
    Test_Check "term flat weekly: same instalment", s(1, 3) + s(1, 4), 1100
    s = Loan_BuildSchedule(10000, 12, 12, "Flat", "Monthly", DateSerial(2026, 1, 10), "Annual")
    Test_Check "annual basis unchanged", s(1, 3) & "/" & s(1, 4), "833/100"
    Setting_Set "WeeklyHoliday", "Fri": Setting_Set "ExtraOffDay", "Sat"
    s = Loan_BuildSchedule(3000, 10, 30, "Flat", "Daily", DateSerial(2026, 1, 9), "Term")
    ok = True
    For k = 1 To 30
        If Weekday(s(k, 2)) = vbFriday Or Weekday(s(k, 2)) = vbSaturday Then ok = False
        If k > 1 Then
            If s(k, 2) <= s(k - 1, 2) Then ok = False
        End If
    Next k
    Test_Check "daily skips both off-days", ok, True
    s = Loan_BuildSchedule(3000, 10, 12, "Flat", "Daily", DateSerial(2026, 1, 11), "Term", "Sun,Tue,Thu")
    ok = True
    For k = 1 To 12
        Select Case Weekday(s(k, 2))
            Case vbSunday, vbTuesday, vbThursday
            Case Else: ok = False
        End Select
    Next k
    Test_Check "daily on chosen collection days only", ok, True
    Setting_Set "ExtraOffDay", "None"
    d = Loan_FirstDue(DateSerial(2026, 1, 5), "Weekly", "Wed")             ' Mon 5 Jan -> Wed 14 Jan
    Test_Check "weekly first due on chosen weekday", Weekday(d), vbWednesday
    d = Loan_FirstDue(DateSerial(2026, 1, 5), "Monthly", "", 31)            ' day 31 -> end of February
    Test_Check "monthly day 31 clamps to month end", Format$(d, "yyyy-mm-dd"), "2026-02-28"
    Test_Check "age bucket from settings", Loan_AgeBucket(45) & "/" & Loan_AgeBucket(120) & "/" & Loan_AgeBucket(200), "2/3/4"
End Sub

' Every account role used by the program points at an existing account.
Private Sub Test_AccountMap()
    Dim k As Variant
    Test_Step "account roles"
    Test_Check "account roles all valid", Acc_MapProblems(), ""
    For Each k In Array("CASH", "LOAN_PRINCIPAL", "LOAN_SC_INCOME", "LOAN_FEE", "SAV_COMPULSORY", "SAV_DPS", "SAV_FDR", _
                        "INSURANCE_FUND", "PARTNER_CAPITAL", "PARTNER_DRAWINGS", "SALARY_ADVANCE", "FORM_FEE", "PASSBOOK_FEE")
        Test_Check "role " & k, Acc_Exists(Acc_For(CStr(k))), True
    Next k
    Test_Check "loan role = 1201 (unchanged)", ACC_LOAN, "1201"
    Test_Check "cash role = 1101 (unchanged)", Acc_For("CASH"), "1101"
End Sub

Private Sub Test_S34()
    Dim rates As Object, a As Object
    Set rates = NewDict()
    rates("RESERVE") = 15: rates("BADLOAN") = 10: rates("CDF") = 3: rates("OTHER") = 0
    Set a = YE_Allocate(100000, 0, rates)
    Test_Check "s34 reserve", a("Reserve"), 15000
    Test_Check "s34 badloan", a("BadLoan"), 10000
    Test_Check "s34 cdf", a("CDF"), 3000
    Test_Check "s34 dividend", a("Dividend"), 72000
    Set a = YE_Allocate(100000, 20000, rates)
    Test_Check "s34 loss offset", a("LossOffset"), 20000
    Test_Check "s34 dividend after loss", a("Dividend"), 52000
    Set a = YE_Allocate(100000, 50000, rates)
    Test_Check "s34 half remainder cap", a("LossOffset"), 36000
    Dim msg As String
    Set a = YE_FundRates(msg)
    Test_Check "reserve floor 15", a("RESERVE") >= 15, True
    Test_Check "cdf 3", a("CDF"), 3
End Sub

Private Function NewMember(ByVal nm As String, ByVal mobile As String) As String
    Dim d As Object
    Set d = NewDict()
    d("NameBn") = nm: d("FatherOrHusband") = "Test Father": d("Mobile") = mobile
    d("AdmissionDate") = DateSerial(2025, 1, 1): d("NomineeName") = "Test Nominee": d("NomineeSharePct") = 100
    d("DOB") = DateSerial(1990, 1, 1)
    NewMember = Mem_Save(d)
End Function

Private Sub Test_Postings()
    Dim a As String, b As String, hdr As Object, lines As Collection, rid As String, sid As String, tdr As Currency, tcr As Currency
    Dim lid As String, l As Object, outP As Double, rid2 As String, v As Variant, n As Long, u As Object, uid As String, i As Long
    Dim bl As Variant, bid As String, pl As Object
    Test_Step "setup members"
    Setting_Set "OrgName_bn", "Test Samity": Setting_Set "SocietyType", "COLONY"
    Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0": Setting_Set "OneOpenLoanOnly", "0"
    a = NewMember("Member A", "01711000001")
    b = NewMember("Member B", "01711000002")
    sid = Sav_FindAccount(a, "Compulsory")
    Test_Check "compulsory account opened", LenB(sid) > 0, True
    Test_Step "duplicate NID"
    Dim dupe As Object, testNid As String
    testNid = "1990" & Format$(100000000 + Val(Mid$(a, 2)), "000000000")
    Set dupe = Data_GetRecord("tblMembers", a)
    dupe("NID") = testNid: Mem_Save dupe, a
    Set dupe = NewDict()
    dupe("NameBn") = "Member C": dupe("FatherOrHusband") = "F": dupe("Mobile") = "01711000009"
    dupe("AdmissionDate") = Date: dupe("NomineeName") = "N": dupe("NomineeSharePct") = 100: dupe("NID") = testNid
    Test_Check "duplicate NID refused", LenB(Mem_Validate(dupe, "")) > 0, True
    ' receipt: admission fee + 5 shares + savings
    Test_Step "receipt"
    Set lines = New Collection
    lines.Add Rcpt_NewLine("AdmissionFee", 100, a)
    lines.Add Rcpt_NewLine("Share", 5 * Shr_FaceValue(), a, 5)
    lines.Add Rcpt_NewLine("Savings", 3000, sid)    ' 25% of the 12,000 test loan
    Set hdr = NewDict()
    hdr("ReceiptDate") = Date: hdr("MemberID") = a: hdr("PayMode") = "Cash"
    rid = Rcpt_Post(hdr, lines)
    Test_Check "receipt no prefix", Left$(NzStr(Data_GetRecord("tblReceipts", rid)("ReceiptNo")), 4), Setting_Get("ReceiptPrefix", "RCP") & "-"
    Test_Check "shares held", Shr_Qty(a), 5
    Test_Check "savings balance", Sav_Balance(sid), 3000
    Test_Check "admission recorded", Mem_AdmissionPaid(a), True
    Post_TrialBalance Date, tdr, tcr
    Test_Check "trial balance balanced", tdr = tcr, True
    ' unbalanced voucher refused
    Test_Step "unbalanced voucher"
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("CASH"), 100, 0
    Post_AddLine lines, Acc_For("OTHER_INCOME"), 0, 99
    Test_Check "unbalanced refused", LenB(Post_Validate(VT_JOURNAL, Date, lines)) > 0, True
    ' loan: apply, approve, disburse, pay, void
    Test_Step "loan"
    lid = Loan_Apply(a, "LP001", 12000, 12, "Test", Date)
    Loan_AddGuarantor lid, b, "", "", "", "Other", ""
    Loan_AddGuarantor lid, "", "Outside Guarantor", "1234567890", "01811000003", "Other", "Dhaka"
    Loan_Approve lid, 12000, "TEST-RES-1", Date
    Loan_Disburse lid, Date, Date + 30, Acc_For("CASH")
    Set l = Data_GetRecord("tblLoans", lid)
    Test_Check "loan active", NzStr(l("Status")), "Active"
    Test_Check "loan outstanding", Loan_OutstandingPrincipal(lid), 12000
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Loan", 1120, lid)
    Set hdr = NewDict()
    hdr("ReceiptDate") = Date: hdr("MemberID") = a: hdr("PayMode") = "Cash"
    rid2 = Rcpt_Post(hdr, lines)
    Test_Check "loan after payment", Loan_OutstandingPrincipal(lid), 11000
    Test_Check "sc collected", Loan_OutstandingSC(lid), 1320
    Rcpt_Void rid2, "test void"
    Test_Check "void restores loan", Loan_OutstandingPrincipal(lid), 12000
    Test_Check "void marks receipt", NzNum(Data_GetRecord("tblReceipts", rid2)("IsVoid")), 1
    ' v2.0.0: a search marks the borrower; paying the whole amount still owed closes the loan
    Test_Check "search tag shows the loan", InStr(Mem_KindTag(a), T("mem.tag.loan")) > 0, True
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Loan", Loan_PayoffAmount(lid, Date), lid)
    Set hdr = NewDict()
    hdr("ReceiptDate") = Date: hdr("MemberID") = a: hdr("PayMode") = "Cash"
    Rcpt_Post hdr, lines
    Test_Check "pay-off closes the loan", NzStr(Data_GetRecord("tblLoans", lid)("Status")), "Closed"
    Test_Check "pay-off: nothing owed", Loan_OutstandingPrincipal(lid) + Loan_OutstandingSC(lid), 0
    Post_TrialBalance Date, tdr, tcr
    Test_Check "trial balance after void", tdr = tcr, True
    ' colony billing: never twice
    Test_Step "billing"
    Set u = NewDict()
    u("UnitType") = "Flat": u("UnitNo") = "T-" & Format$(Now, "hhnnss"): u("BlockRoadMarket") = "Test"
    u("OwnerMemberID") = a: u("MonthlyCharge") = 1500: u("IsActive") = 1
    uid = Unit_Save(u)
    n = Bill_Generate("2099-01", Date)
    Test_Check "bills generated", n > 0, True
    Test_Check "no double billing", Bill_Generate("2099-01", Date), 0
    ' the amount offered on the collection screen (with late fee) clears the bill exactly
    bl = Data_Select("tblBills", "UnitID", uid)
    If Not IsEmpty(bl) Then
        bid = NzStr(bl(1, 1))
        Set pl = Bill_PlanPayment(bid, Bill_DueWithFee(bid, DateSerial(2099, 3, 1)), DateSerial(2099, 3, 1))
        Test_Check "late bill: offered amount clears it", NzStr(pl("Error")) & "|" & pl("Receivable"), "|" & Bill_Outstanding(bid)
    Else
        Test_Check "late bill: test bill found", "no", "yes"
    End If
    ' diagnostics: every check OK
    Test_Step "diagnostics"
    v = Diag_Run()
    n = 0
    For i = 1 To UBound(v, 1)
        If v(i, 2) <> T("diag.ok") Then n = n + 1: Debug.Print "DIAG FAIL: "; v(i, 1); " "; v(i, 3)
    Next i
    Test_Check "diagnostics all OK", n, 0
End Sub

' Acceptance tests of the v1.8.0 spec (section 8), on the test data of this dev build.
' Every check compares the change caused by one action (before / after), so earlier test rows do not matter.
Private Function TestProduct() As String
    Dim d As Object, r As Long
    r = Data_FindRow("tblLoanProducts", "Code", "TST")
    If r > 0 Then TestProduct = NzStr(Data_Lo("tblLoanProducts").DataBodyRange.Cells(r, 1).Value2): Exit Function
    Set d = NewDict()
    d("Code") = "TST": d("Name_bn") = "Test": d("Name_en") = "Test": d("Method") = "Flat": d("RatePct") = 10
    d("Frequency") = "Monthly": d("MaxAmount") = 0: d("MaxTenure") = 0: d("ProcessingFeePct") = 0: d("PenaltyType") = "None"
    d("PenaltyValue") = 0: d("GraceDays") = 0: d("MinSavingsPct") = 0: d("GuarantorsRequired") = 0: d("IsActive") = 1
    d("RateBasis") = "Term": d("InsuranceFeePct") = 0: d("SavingsPerInst") = 0: d("LoanType") = "Cash"
    TestProduct = Data_Add("tblLoanProducts", d)
End Function

Private Function TestLoan(ByVal memberID As String, ByVal amt As Double, ByVal n As Long, ByVal savPer As Double, _
                          ByVal disb As Date, ByVal firstDue As Date) As String
    Dim o As Object
    Set o = NewDict()
    o("RateBasis") = "Term": o("Frequency") = "Monthly": o("SavingsPerInst") = savPer
    TestLoan = Loan_Apply(memberID, TestProduct(), amt, n, "Acceptance", disb, o)
    Loan_AddGuarantor TestLoan, "", "Acceptance Guarantor", "", "01811000009", "Other", "Test address", 1   ' v1.9.0: one is required
    Loan_Approve TestLoan, amt, "TEST-RES-ACC", disb
    Loan_Disburse TestLoan, disb, firstDue, Acc_For("CASH")
End Function

Private Function PayLoan(ByVal memberID As String, ByVal loanID As String, ByVal amt As Double, ByVal d As Date) As String
    Dim lines As New Collection, hdr As Object
    lines.Add Rcpt_NewLine("Loan", amt, loanID)
    Set hdr = NewDict()
    hdr("ReceiptDate") = d: hdr("MemberID") = memberID: hdr("PayMode") = "Cash"
    PayLoan = Rcpt_Post(hdr, lines)
End Function

Private Sub Test_Acceptance()
    Dim cash0 As Currency, cash1 As Currency, bank0 As Currency, pid As String, rec As Object, pt0 As Object, pt1 As Object
    Dim tot0 As Double, a As String, b As String, lid As String, out0 As Double, sid As String, sv0 As Double, lines As Collection
    Dim did As String, sv As Object, cnt0 As Double, bal0 As Double, vid As String, fund0 As Double, days As Long, outP As Double
    Dim agg As Object, ye As Object, grp() As Double, bc As Long, e As Variant, i As Long, found As Boolean, dueD As Date
    Dim hdr As Object, minSav As String, area As Object, areaID As String, l As Object, n As Long
    Test_Step "acceptance"
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    Setting_Set "SavBreakFee", "0": Setting_Set "SavBreakProfitPct", "0": Setting_Set "AllocationMethod", "InterestFirst"
    minSav = Setting_Get("MinMonthlySavings", "200")
    Setting_Set "MinMonthlySavings", "0"
    Set area = NewDict(): area("AreaName") = "ACC-" & Format$(Now, "hhnnss"): area("IsActive") = 1
    areaID = Data_Add("tblAreas", area)
    a = NewMember("Accept A", "01711000101"): b = NewMember("Accept B", "01711000102")
    Set rec = NewDict(): rec("AreaID") = areaID
    Data_Update "tblMembers", a, rec: Data_Update "tblMembers", b, rec
    ' 1. partner invests 50,000
    pid = NzStr(Partner_List()(0, 0))
    Set pt0 = Partner_Totals(pid, Date): tot0 = Partner_TotalCapital(Date): cash0 = Acc_Balance(Acc_For("CASH"), Date)
    Set rec = NewDict()
    rec("TxnDate") = Date: rec("PartnerID") = pid: rec("TxnType") = "Invest": rec("Amount") = 50000: rec("CashAccount") = Acc_For("CASH")
    Partner_Post rec
    Set pt1 = Partner_Totals(pid, Date)
    Test_Check "T1 partner capital +50,000", pt1("Capital") - pt0("Capital"), 50000
    Test_Check "T1 total capital +50,000", Partner_TotalCapital(Date) - tot0, 50000
    Test_Check "T1 cash +50,000", Acc_Balance(Acc_For("CASH"), Date) - cash0, 50000
    ' 2. bank withdrawal 20,000 (contra: bank -> cash)
    cash0 = Acc_Balance(Acc_For("CASH"), Date): bank0 = Acc_Balance(Acc_For("BANK"), Date)
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("CASH"), 20000, 0
    Post_AddLine lines, Acc_For("BANK"), 0, 20000
    Post_Voucher VT_CONTRA, Date, "Acceptance bank withdrawal", "Test", "", lines
    Test_Check "T2 bank -20,000", Acc_Balance(Acc_For("BANK"), Date) - bank0, -20000
    Test_Check "T2 cash +20,000", Acc_Balance(Acc_For("CASH"), Date) - cash0, 20000
    ' 3. 10,000 at 10% flat for the whole term, 10 instalments -> 1,100; one collection
    out0 = Loan_TotalOutstanding()
    lid = TestLoan(a, 10000, 10, 0, Date, Date + 30)
    Set l = Data_GetRecord("tblLoans", lid)
    Test_Check "T3 instalment 1,100", NzNum(l("InstallmentAmount")), 1100
    PayLoan a, lid, 1100, Date
    Test_Check "T3 principal collected 1,000 -> outstanding 9,000", Loan_OutstandingPrincipal(lid), 9000
    Test_Check "T3 interest collected 100", 1000 - Loan_OutstandingSC(lid), 100
    Test_Check "T3 field outstanding +9,000", Loan_TotalOutstanding() - out0, 9000
    ' 4. same loan with 50 compulsory savings: 1,150 receipt
    sid = Sav_FindAccount(b, "Compulsory"): sv0 = Sav_Balance(sid)
    lid = TestLoan(b, 10000, 10, 50, Date, Date + 30)
    Test_Check "T4 instalment 1,150", NzNum(Data_GetRecord("tblLoans", lid)("InstallmentAmount")), 1150
    PayLoan b, lid, 1150, Date
    Test_Check "T4 savings +50", Sav_Balance(sid) - sv0, 50
    Test_Check "T4 loan outstanding 9,000", Loan_OutstandingPrincipal(lid), 9000
    Test_Check "T4 interest 100", 1000 - Loan_OutstandingSC(lid), 100
    Test_Check "T4 trial balance", Dash_ReconOK(Dash_Agg(Date)), True
    ' 5. break a 12,000 DPS
    did = Sav_Open(a, "DPS", 1000, 12, 0, Date)
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Savings", 12000, did)
    Set hdr = NewDict(): hdr("ReceiptDate") = Date: hdr("MemberID") = a: hdr("PayMode") = "Cash"
    Rcpt_Post hdr, lines
    Set sv = Dash_Savings(Date): cnt0 = sv("DPS")(0): bal0 = sv("DPS")(1): cash0 = Acc_Balance(Acc_For("CASH"), Date)
    vid = Sav_Break(did, Date, Acc_For("CASH"), "acceptance")
    Set sv = Dash_Savings(Date)
    Test_Check "T5 DPS count -1", cnt0 - sv("DPS")(0), 1
    Test_Check "T5 DPS total -12,000", bal0 - sv("DPS")(1), 12000
    Test_Check "T5 cash -payout", cash0 - Acc_Balance(Acc_For("CASH"), Date), 12000
    ' 6. borrower dies with 6,000 outstanding
    Set lines = Post_NewLines()
    Post_AddLine lines, Acc_For("CASH"), 10000, 0
    Post_AddLine lines, Acc_For("INSURANCE_FUND"), 0, 10000
    Post_Voucher VT_RECEIPT, Date, "Acceptance fund contribution", "Test", "", lines
    lid = TestLoan(b, 6000, 6, 0, Date, Date + 30)
    fund0 = Fund_Balance(Date): out0 = Loan_TotalOutstanding()
    Fund_DeathAdjust lid, Date, "Death", "acceptance"
    Test_Check "T6 fund -6,000", fund0 - Fund_Balance(Date), 6000
    Test_Check "T6 loan closed", NzStr(Data_GetRecord("tblLoans", lid)("Status")), "DeathAdjusted"
    Test_Check "T6 not a bad loan", Loan_IsBad(lid, Date + 400, days, outP), False
    Test_Check "T6 outstanding -6,000", out0 - Loan_TotalOutstanding(), 6000
    ' 7. net profit = income and expenditure (this financial year)
    Set agg = Dash_Agg(Date)
    Set ye = YE_Compute(Date, False)
    Test_Check "T7 net profit = I&E", RoundHalfUp(Dash_NetProfit(agg, DP_YEAR), 2), RoundHalfUp(ye("Income") - ye("Expense"), 2)
    ' 8. cash + bank = all inflows - all outflows
    Test_Check "T8 cash + bank reconcile", Abs(agg("cbBal") - (agg("cbIn") - agg("cbOut"))) < 0.01, True
    Test_Check "T8 trial balance balanced", agg("tbDr") = agg("tbCr"), True
    ' 9. the collection sheet lists exactly the members due (A has an instalment due, B is fully paid ahead / nothing due)
    lid = TestLoan(a, 2000, 4, 0, Date, Date + 1)
    dueD = Data_GetRecord("tblLoanSchedule", NzStr(Data_Select("tblLoanSchedule", "LoanID", lid)(1, 1)))("DueDate")
    e = Fld_DueRows("", areaID, dueD, True)
    found = False
    If Not IsEmpty(e) Then
        For i = 1 To UBound(e, 1)
            If e(i, FD_MEMID) = a Then found = True
        Next i
    End If
    Test_Check "T9 due member listed", found, True
    n = 0
    If Not IsEmpty(e) Then n = UBound(e, 1)                 ' not IIf: UBound(Empty) fails even in the unused branch
    Test_Check "T9 only the due member (B owes nothing that day)", n, 1
    Setting_Set "MinMonthlySavings", minSav
    ' bad-loan rule: past the end date with a balance
    Test_Check "bad loan after end date", Loan_IsBad(lid, dueD + 400, days, outP), True
End Sub

' Performance (v1.8.0 spec): 5,000 members and 100,000 savings transactions (bulk), then timings.
' Run by hand on a COPY of a dev build: Alt+F8 > Perf_Run. Writes nothing to the ledger.
Public Function Perf_Run() As String
    Dim t0 As Double, a() As Variant, i As Long, nc As Long, out As String, b() As Variant, nm As Long, ids() As String
    Dim st As tAppState, cM As Long, cS As Long, v As Variant
    st = AppBegin()
    t0 = Timer
    nm = 5000
    nc = UBound(Data_ColNames("tblMembers")) + 1
    ReDim a(1 To nm, 1 To nc)
    ReDim ids(1 To nm)
    For i = 1 To nm
        ids(i) = "PM" & Format$(i, "00000")
        a(i, Data_Col("tblMembers", "MemberID")) = ids(i)
        a(i, Data_Col("tblMembers", "MemberNo")) = "P" & i
        a(i, Data_Col("tblMembers", "NameBn")) = "Perf Member " & i
        a(i, Data_Col("tblMembers", "Mobile")) = "0171" & Format$(i, "0000000")
        a(i, Data_Col("tblMembers", "Status")) = "Active"
        a(i, Data_Col("tblMembers", "AdmissionDate")) = CDbl(DateSerial(2024, 1, 1))
        a(i, Data_Col("tblMembers", "IsVoid")) = 0
    Next i
    Data_AppendRows "tblMembers", a
    out = out & "members " & nm & ": " & Format$(Timer - t0, "0.0") & " s" & vbLf
    t0 = Timer
    nc = UBound(Data_ColNames("tblSavingsTxn")) + 1
    ReDim b(1 To 100000, 1 To nc)
    cM = Data_Col("tblSavingsTxn", "MemberID"): cS = Data_Col("tblSavingsTxn", "SavAccID")
    For i = 1 To 100000
        b(i, 1) = "PT" & Format$(i, "0000000")
        b(i, Data_Col("tblSavingsTxn", "TxnDate")) = CDbl(DateSerial(2024, 1, 1) + (i Mod 700))
        b(i, cS) = "PSA" & Format$((i Mod nm) + 1, "00000")
        b(i, cM) = ids((i Mod nm) + 1)
        b(i, Data_Col("tblSavingsTxn", "TxnType")) = "Deposit"
        b(i, Data_Col("tblSavingsTxn", "Amount")) = 100
        b(i, Data_Col("tblSavingsTxn", "IsVoid")) = 0
    Next i
    Data_AppendRows "tblSavingsTxn", b
    out = out & "savings txns 100,000 written: " & Format$(Timer - t0, "0.0") & " s" & vbLf
    Data_ClearCache
    t0 = Timer: v = Data_GetAll("tblSavingsTxn")
    out = out & "read whole table: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: v = Sav_Balance("PSA00001")
    out = out & "one account balance (" & v & "): " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: v = Sav_GrandTotal()
    out = out & "grand total (" & v & "): " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: v = Mem_Search("Perf Member 4999")
    out = out & "member search: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: R_TrialBalance Date
    out = out & "trial balance report: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: v = Dash_Agg(Date).Count
    out = out & "dashboard ledger pass: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: v = Dash_Savings(Date).Count
    out = out & "dashboard savings pass: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: Dash_Refresh
    out = out & "home dashboard refresh: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    t0 = Timer: R_Dashboard Date
    out = out & "full dashboard report: " & Format$(Timer - t0, "0.00") & " s" & vbLf
    AppEnd st
    Dim fh As Integer
    fh = FreeFile
    Open ThisWorkbook.Path & "\perf_run.txt" For Output As #fh
    Print #fh, out
    Close #fh
    Debug.Print out
    UI_Info out
    Perf_Run = out
End Function

' Posting speed: times the single-record write path (one member, one receipt) and its parts.
' Run by hand on a COPY of a dev build (it posts real test entries): Alt+F8 > Perf_Post.
' Result: MsgBox + perf_post.txt next to the workbook.
Public Sub Perf_Post()
    Dim t0 As Double, i As Long, out As String, a As Object, id As String, sid As String
    Dim lines As Collection, hdr As Object, st As tAppState, wsh As Worksheet, fh As Integer
    If Not Lic_CanWrite() Then UI_Info "Perf_Post needs a writable licence": Exit Sub
    Set wsh = Data_Lo("tblAudit").Parent
    t0 = Timer
    For i = 1 To 10: Sheet_Unprotect wsh: Sheet_Protect wsh: Next i
    out = out & "unprotect+protect x10: " & Format$(Timer - t0, "0.000") & " s" & vbLf
    t0 = Timer
    For i = 1 To 10: id = Sec_Sha256Hex(String$(200, "a") & i): Next i
    out = out & "sha256 x10: " & Format$(Timer - t0, "0.000") & " s" & vbLf
    t0 = Timer
    For i = 1 To 10: id = Seq_Next("tblAudit"): Next i
    out = out & "Seq_Next x10: " & Format$(Timer - t0, "0.000") & " s" & vbLf
    t0 = Timer
    For i = 1 To 10: Audit_Log "PERF", "perf", CStr(i), "perf test": Next i
    out = out & "Audit_Log x10: " & Format$(Timer - t0, "0.000") & " s" & vbLf
    For i = 1 To 2
        If i = 2 Then st = AppBegin()
        t0 = Timer
        Set a = NewDict()
        a("NameBn") = "Perf " & i: a("NameEn") = "Perf " & i: a("FatherOrHusband") = "F"
        a("Mobile") = "0181" & Format$(2000000 + i, "0000000"): a("AdmissionDate") = DateSerial(Year(Date) - 1, 7, 1)
        a("NomineeName") = "N": a("NomineeSharePct") = 100
        id = Mem_Save(a)
        out = out & IIf(i = 2, "[outer AppBegin] ", "") & "Mem_Save: " & Format$(Timer - t0, "0.000") & " s" & vbLf
        t0 = Timer
        sid = Sav_FindAccount(id, "Compulsory")
        Set lines = New Collection
        lines.Add Rcpt_NewLine("AdmissionFee", 100, id)
        lines.Add Rcpt_NewLine("Savings", 500, sid)
        Set hdr = NewDict()
        hdr("ReceiptDate") = Date: hdr("MemberID") = id: hdr("PayMode") = "Cash"
        Rcpt_Post hdr, lines
        out = out & IIf(i = 2, "[outer AppBegin] ", "") & "Rcpt_Post (2 lines): " & Format$(Timer - t0, "0.000") & " s" & vbLf
        If i = 2 Then AppEnd st
    Next i
    fh = FreeFile
    Open ThisWorkbook.Path & "\perf_post.txt" For Output As #fh
    Print #fh, out
    Close #fh
    Debug.Print out
    UI_Info out
End Sub

' v1.9.0: guarantor 1 mandatory, guarantor 2 optional, two references, free-text addresses.
Private Function Party(ByVal memberID As String, ByVal nm As String, ByVal mob As String, ByVal addr As String) As Object
    Dim d As Object
    Set d = NewDict()
    If LenB(memberID) > 0 Then d("MemberID") = memberID
    d("Name") = nm: d("Mobile") = mob: d("Address") = addr: d("Relation") = "Other"
    Set Party = d
End Function

Private Sub Test_LoanParties()
    Dim a As String, b As String, c As String, lid As String, p As Object, n0 As Long, msg As String, where As Long
    Dim blank As Object, ok As Boolean, addr As String
    Test_Step "loan guarantors and references"
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    Setting_Set "GuarantorMin", "1": Setting_Set "LoanRefsRequired", "0"
    a = NewMember("Party A", "01711000201"): b = NewMember("Party B", "01711000202"): c = NewMember("Party C", "01711000203")
    Set blank = NewDict()
    Test_Check "needed = 1 (setting) for a 0-guarantor product", Loan_GuarantorsNeeded(TestProduct()), 1
    Test_Check "never more than 2", Loan_MaxGuarantors(), 2
    ' guarantor 1 is mandatory: nothing saved without it
    n0 = Data_Count("tblLoans")
    msg = Loan_CheckParties(a, TestProduct(), blank, Nothing, Nothing, Nothing, where)
    Test_Check "no guarantor 1 refused", LenB(msg) > 0, True
    Test_Check "error points at tab 1", where, 1
    On Error Resume Next
    lid = Loan_ApplyWithParties(a, TestProduct(), 5000, 5, "Parties", Date, Nothing, blank, Nothing, Nothing, Nothing)
    ok = (Err.Number <> 0)
    On Error GoTo 0
    Test_Check "apply without guarantor 1 raises", ok, True
    Test_Check "no loan row added", Data_Count("tblLoans"), n0
    ' outside guarantor 1 needs name, mobile and address
    Test_Check "guarantor 1 without address refused", LenB(Loan_CheckGuarantor(Party("", "Outside", "01811000201", ""), a, 1)) > 0, True
    Test_Check "guarantor 1 bad mobile refused", LenB(Loan_CheckGuarantor(Party("", "Outside", "12345", "Road 1"), a, 1)) > 0, True
    Test_Check "borrower cannot guarantee", LenB(Loan_CheckGuarantor(Party(a, "", "", ""), a, 1)) > 0, True
    ' guarantor 2 optional; the same person twice refused
    Test_Check "guarantor 2 blank is fine", Loan_CheckParties(a, TestProduct(), Party(b, "", "", ""), blank, Nothing, Nothing), ""
    msg = Loan_CheckParties(a, TestProduct(), Party(b, "", "", ""), Party(b, "", "", ""), Nothing, Nothing, where)
    Test_Check "same guarantor twice refused", LenB(msg) > 0 And where = 2, True
    msg = Loan_CheckParties(a, TestProduct(), Party(b, "", "", ""), Nothing, Party("", "Ref", "", ""), Nothing, where)
    Test_Check "reference without mobile refused (tab 3)", LenB(msg) > 0 And where = 3, True
    ' apply with guarantor 1 (member), guarantor 2 (outside, multi-line free-text address) and two references
    addr = "House 12, Road 5" & vbLf & "Mirpur, Dhaka"
    lid = Loan_ApplyWithParties(a, TestProduct(), 5000, 5, "Parties", Date, Nothing, Party(b, "", "", ""), _
              Party("", "Outside Two", "01811000202", addr), Party("", "Ref One", "01911000201", "Ward 7, Free text"), _
              Party("", "Ref Two", "01911000202", ""))
    Test_Check "guarantors saved", Loan_GuarantorCount(lid), 2
    Test_Check "references saved", Loan_ReferenceCount(lid), 2
    Set p = Loan_Parties(lid)
    Test_Check "G1 is the member", NzStr(p("G1")("MemberID")), b
    Test_Check "G2 address kept as typed", NzStr(p("G2")("Address")), addr
    Test_Check "R1 address free text", NzStr(p("R1")("Address")), "Ward 7, Free text"
    Test_Check "R2 mobile", NzStr(p("R2")("Mobile")), "01911000202"
    ' correcting the application: guarantor 2 removed, guarantor 1 changed (old rows voided, not deleted)
    Loan_SaveParties lid, Party(c, "", "", ""), Nothing, Party("", "Ref One", "01911000201", "New address"), Nothing
    Set p = Loan_Parties(lid)
    Test_Check "after edit: one guarantor", Loan_GuarantorCount(lid), 1
    Test_Check "after edit: G1 = C", NzStr(p("G1")("MemberID")), c
    Test_Check "after edit: no G2", p.Exists("G2"), False
    Test_Check "after edit: one reference", Loan_ReferenceCount(lid), 1
    Test_Check "old rows kept as void", UBound(Data_Select("tblGuarantors", "LoanID", lid, True), 1), 3
    ' references required by Settings
    Setting_Set "LoanRefsRequired", "2"
    msg = Loan_CheckParties(a, TestProduct(), Party(b, "", "", ""), Nothing, Party("", "Ref", "01911000203", ""), Nothing, where)
    Test_Check "2 references required -> refused with 1", LenB(msg) > 0 And where = 3, True
    Setting_Set "LoanRefsRequired", "0"
    ' approval checks the guarantor count
    Test_Check "approve with guarantor 1 ok", ApproveOK(lid), True
End Sub

Private Function ApproveOK(ByVal lid As String) As Boolean
    On Error GoTo EH
    Loan_Approve lid, 5000, "TEST-RES-PARTY", Date
    ApproveOK = True
EH:
End Function

'--- v1.10.0 FDR life cycle --------------------------------------------------------------------
' Same numbers as tests/test_reference.py (fdr_*).
Private Sub Test_FdrMath()
    Test_Step "fdr maths"
    Test_Check "FDR 1,00,000 at 12% monthly = 1,000", Fdr_PeriodProfit(100000, 12, 12, "Monthly"), 1000
    Test_Check "FDR quarterly = 3,000", Fdr_PeriodProfit(100000, 12, 12, "Quarterly"), 3000
    Test_Check "FDR at maturity (1 year) = 12,000", Fdr_PeriodProfit(100000, 12, 12, "Maturity"), 12000
    Test_Check "FDR term profit monthly = 12,000", Fdr_TermProfit(100000, 12, 12, "Monthly"), 12000
    Test_Check "FDR term profit quarterly = 12,000", Fdr_TermProfit(100000, 12, 12, "Quarterly"), 12000
    Test_Check "7 months quarterly: 3 cycles", Fdr_CycleCount(7, Fdr_CycleMonths("Quarterly", 7)), 3
    Test_Check "7 months quarterly: last cycle 1 month", Fdr_CycleLen(3, 3, 7), 1
    Test_Check "7 months quarterly at 12%: 3,000 + 3,000 + 1,000", Fdr_TermProfit(100000, 12, 7, "Quarterly"), 7000
    Test_Check "10 years monthly: 120 cycles", Fdr_CycleCount(120, Fdr_CycleMonths("Monthly", 120)), 120
    Test_Check "cycle 1 from 31 Jan ends 28 Feb", Fdr_CycleEnd(DateSerial(2026, 1, 31), 1, 1, 12), DateSerial(2026, 2, 28)
    Test_Check "cycle 2 from 31 Jan ends 31 Mar", Fdr_CycleEnd(DateSerial(2026, 1, 31), 2, 1, 12), DateSerial(2026, 3, 31)
    Test_Check "last cycle ends on maturity", Fdr_CycleEnd(DateSerial(2026, 1, 15), 3, 3, 7), DateSerial(2026, 8, 15)
End Sub

Private Function FdrDeposit(ByVal memberID As String, ByVal fid As String, ByVal amt As Double, ByVal d As Date) As String
    Dim lines As New Collection, hdr As Object
    lines.Add Rcpt_NewLine("Savings", amt, fid)
    Set hdr = NewDict(): hdr("ReceiptDate") = d: hdr("MemberID") = memberID: hdr("PayMode") = "Cash"
    FdrDeposit = Rcpt_Post(hdr, lines)
End Function

Private Sub Test_Fdr()
    Dim a As String, openD As Date, f1 As String, f2 As String, f3 As String, ok As Boolean, cash0 As Double, n As Long
    Dim acc As Object, mt As Boolean
    Test_Step "fdr life cycle"
    Setting_Set "ApprovalWorkflow", "0": Setting_Set "SavBreakFee", "0": Setting_Set "SavBreakProfitPct", "0"
    openD = DateAdd("m", -3, Date) - 1                       ' 3 monthly cycles have ended by today
    If Post_IsLocked(openD) Then Test_Check "fdr posting tests (month locked)", "skipped", "skipped": Exit Sub
    a = NewMember("FDR A", "01711000301")
    ' monthly payout: 3 cycles x 1,000, credited once
    f1 = Sav_Open(a, "FDR", 100000, 12, 12, openD, "Monthly", "Monthly")
    Test_Check "maturity date = open + 12 months", CDbl(Data_GetRecord("tblSavingsAcc", f1)("MaturityDate")), CDbl(DateAdd("m", 12, openD))
    FdrDeposit a, f1, 100000, openD
    n = Fdr_AccrueOne(f1, Date)
    Test_Check "3 monthly cycles credited", n, 3
    Test_Check "accrued profit 3,000 in the FDR", Sav_ProfitUnpaid(f1), 3000
    Test_Check "principal stays 1,00,000", Sav_Principal(f1), 100000
    Test_Check "FDR balance = principal + accrued profit", Sav_Balance(f1), 103000
    Test_Check "second run credits nothing", Fdr_AccrueOne(f1, Date), 0
    Fdr_Accrue Date
    Test_Check "all-FDR run: still 3,000", Sav_ProfitUnpaid(f1), 3000
    ' cash payout of the profit only
    On Error Resume Next
    Sav_Withdraw f1, 3500, Date, Acc_For("CASH"), "too much"
    ok = (Err.Number <> 0)
    On Error GoTo 0
    Test_Check "cannot pay more than the accrued profit", ok, True
    cash0 = Acc_Balance(Acc_For("CASH"), Date)
    Sav_Withdraw f1, 3000, Date, Acc_For("CASH"), "cash"
    Test_Check "profit paid: unpaid 0", Sav_ProfitUnpaid(f1), 0
    Test_Check "profit paid: principal 1,00,000", Sav_Principal(f1), 100000
    Test_Check "cash -3,000", cash0 - Acc_Balance(Acc_For("CASH"), Date), 3000
    On Error Resume Next
    Sav_Withdraw f1, 100, Date, Acc_For("CASH"), "principal"
    ok = (Err.Number <> 0)
    On Error GoTo 0
    Test_Check "principal cannot be withdrawn before maturity", ok, True
    ' quarterly payout: 1 cycle x 3,000
    f2 = Sav_Open(a, "FDR", 100000, 12, 12, openD, "Monthly", "Quarterly")
    FdrDeposit a, f2, 100000, openD
    Test_Check "1 quarterly cycle credited", Fdr_AccrueOne(f2, Date), 1
    Test_Check "quarterly profit 3,000", Sav_ProfitUnpaid(f2), 3000
    ' 3-month FDR, profit at maturity: matures, encashed for principal + profit, closed
    f3 = Sav_Open(a, "FDR", 100000, 3, 12, openD, "Monthly", "Maturity")
    FdrDeposit a, f3, 100000, openD
    Fdr_AccrueOne f3, Date, mt
    Set acc = Data_GetRecord("tblSavingsAcc", f3)
    Test_Check "status Matured", NzStr(acc("Status")), "Matured"
    Test_Check "matured flag", mt, True
    Test_Check "term profit credited at maturity", Sav_ProfitUnpaid(f3), 3000
    On Error Resume Next
    FdrDeposit a, f3, 100, Date
    ok = (Err.Number <> 0)
    On Error GoTo 0
    Test_Check "no deposit into a matured FDR", ok, True
    Test_Check "encashment preview 1,03,000", NzNum(Sav_BreakPreview(f3, Date)("Payout")), 103000
    cash0 = Acc_Balance(Acc_For("CASH"), Date)
    Sav_Break f3, Date, Acc_For("CASH"), "test"
    Set acc = Data_GetRecord("tblSavingsAcc", f3)
    Test_Check "encashed: closed", NzStr(acc("Status")), "Closed"
    Test_Check "encashed: balance 0", Sav_Balance(f3), 0
    Test_Check "encashed: cash -1,03,000", cash0 - Acc_Balance(Acc_For("CASH"), Date), 103000
    Test_Check "encashed: no unpaid profit left", Sav_ProfitUnpaid(f3), 0
    Test_Check "fdr trial balance", Dash_ReconOK(Dash_Agg(Date)), True
    Test_SavingsProfit a, openD
End Sub

' v2.0.0: voluntary savings with a rate earn profit every month into the account, once per month,
' even when the payout setting says "at maturity"; it is withdrawn like any other balance.
Private Sub Test_SavingsProfit(ByVal a As String, ByVal openD As Date)
    Dim v As String, me1 As Date, n As Long
    v = Sav_Open(a, "Voluntary", 0, 0, 12, openD, "Monthly", "Maturity")
    FdrDeposit a, v, 10000, openD
    me1 = DateSerial(Year(openD), Month(openD) + 2, 0)        ' end of the first full month after opening
    n = Sav_RunMonthlyProfit(me1)
    Test_Check "voluntary savings: profit credited", Sav_ProfitPosted(v), 100
    Test_Check "voluntary savings: balance + profit", Sav_Balance(v), 10100
    Sav_RunMonthlyProfit me1
    Test_Check "voluntary savings: once a month", Sav_ProfitPosted(v), 100
    Test_Check "savings profit trial balance", Dash_ReconOK(Dash_Agg(Date)), True
End Sub

'--- v1.11.0 easy entry: type-or-pick masters ---------------------------------------------------
Private Sub Test_Easy()
    Dim s1 As String, s2 As String, u1 As String, u2 As String, a1 As String, a2 As String, n0 As Long
    Test_Step "easy entry"
    n0 = Data_Count("tblStaff")
    s1 = Staff_Ensure("Test Officer Rahim", True)
    s2 = Staff_Ensure("  test officer   rahim ", True)
    Test_Check "typed officer added once", s1, s2
    Test_Check "one staff row added", Data_Count("tblStaff"), n0 + 1
    Test_Check "new officer is a collector", NzNum(Data_GetRecord("tblStaff", s1)("IsCollector")), 1
    Test_Check "new officer is active", NzStr(Data_GetRecord("tblStaff", s1)("Status")), "Active"
    Test_Check "list label finds the same officer", Staff_Ensure(Staff_Name(s1) & " - " & NzStr(Data_GetRecord("tblStaff", s1)("Designation")), True), s1
    u1 = Unit_Ensure("T-901 Test Block")
    u2 = Unit_Ensure("t-901   test block")
    Test_Check "typed unit added once", u1, u2
    Test_Check "unit number / block split", NzStr(Data_GetRecord("tblUnits", u1)("UnitNo")) & "|" & NzStr(Data_GetRecord("tblUnits", u1)("BlockRoadMarket")), "T-901|Test Block"
    Dim u3 As String, u4 As String
    u3 = Unit_Ensure("Flat Z-902")
    u4 = Unit_Ensure("Z-902")
    Test_Check "flat prefix normalized and deduped", u3, u4
    Test_Check "flat prefix splits cleanly", NzStr(Data_GetRecord("tblUnits", u3)("UnitType")) & "|" & NzStr(Data_GetRecord("tblUnits", u3)("UnitNo")), "Flat|Z-902"
    a1 = Mem_AreaEnsure("Test New Market")
    a2 = Mem_AreaEnsure("test new  market")
    Test_Check "typed area added once", a1, a2
    Test_Check "empty text = no record", Staff_Ensure("   ", True) & Unit_Ensure("") & Mem_AreaEnsure(""), ""
    Test_Check "easy clean", Easy_Clean("  a   b " & vbLf & "c "), "a b c"
End Sub

'--- v2.1.0 -----------------------------------------------------------------------------------
' True when the call raised (the message is kept in msg).
Private Function SubmitFails(ByVal hdr As Object, ByVal lines As Collection, ByRef msg As String) As Boolean
    On Error Resume Next
    Err.Clear
    Fa_Submit hdr, lines, ROLE_COLLECTOR
    SubmitFails = (Err.Number <> 0)
    msg = Err.Description
    On Error GoTo 0
End Function

Private Function TransferFails(ByVal f As String, ByVal t_ As String, ByVal amt As Double) As Boolean
    On Error Resume Next
    Err.Clear
    Post_CashBankTransfer f, t_, Date, amt
    TransferFails = (Err.Number <> 0)
    On Error GoTo 0
End Function

' Cash -> bank and bank -> cash: one contra voucher each, balances move, nothing else does.
Private Sub Test_CashTransfer()
    Dim cash As String, bank As String, c0 As Currency, b0 As Currency, vid As String, h As Object, agg0 As Object, agg1 As Object
    Dim tdr As Currency, tcr As Currency, inc0 As Double, rv As String
    Test_Step "cash bank transfer"
    cash = Acc_For("CASH"): bank = Acc_For("BANK")
    c0 = Acc_Balance(cash, Date): b0 = Acc_Balance(bank, Date)
    Set agg0 = Dash_Agg(Date)
    inc0 = Dash_TypeTotal(agg0, "Income", DP_MONTH)
    vid = Post_CashBankTransfer(cash, bank, Date, 1500, "SLIP-001", "Test deposit")
    Set h = Data_GetRecord("tblVouchers", vid)
    Test_Check "transfer: contra voucher", NzStr(h("VoucherType")), VT_CONTRA
    Test_Check "transfer: CV- number", Left$(NzStr(h("VoucherNo")), 3), "CV-"
    Test_Check "transfer: source module", NzStr(h("SourceModule")), "CashTransfer"
    Test_Check "transfer: cash down", Acc_Balance(cash, Date), c0 - 1500
    Test_Check "transfer: bank up", Acc_Balance(bank, Date), b0 + 1500
    Set agg1 = Dash_Agg(Date)
    Test_Check "transfer: dashboard cash", Dash_Bal(agg1, cash), Dash_Bal(agg0, cash) - 1500
    Test_Check "transfer: cash + bank total unchanged", agg1("cbBal"), agg0("cbBal")
    Test_Check "transfer: no income", Dash_TypeTotal(agg1, "Income", DP_MONTH), inc0
    Post_CashBankTransfer bank, cash, Date, 500, "CHQ-77"
    Test_Check "withdrawal: cash", Acc_Balance(cash, Date), c0 - 1000
    Test_Check "withdrawal: bank", Acc_Balance(bank, Date), b0 + 1000
    Test_Check "transfer: same account refused", TransferFails(cash, cash, 100), True
    Test_Check "transfer: zero refused", TransferFails(cash, bank, 0), True
    Test_Check "transfer: non-cash account refused", TransferFails(cash, Acc_For("OTHER_INCOME"), 100), True
    Test_Check "transfer: problem text", LenB(Post_TransferProblem(bank, bank, Date, 1)) > 0, True
    rv = Post_Reverse(vid, "test reversal")
    Test_Check "transfer reversed: cash", Acc_Balance(cash, Date), c0 + 500
    Test_Check "transfer reversed: bank", Acc_Balance(bank, Date), b0 - 500
    Post_TrialBalance Date, tdr, tcr
    Test_Check "transfer: trial balance", tdr = tcr, True
End Sub

' A field officer's collection waits: no voucher, no receipt, dashboard / savings / loan unchanged.
' The Admin corrects an amount and approves (everything moves by the corrected amount), rejects
' another (nothing moves), and approves several at once.
Private Sub Test_FieldApproval()
    Dim a As String, sid As String, lid As String, hdr As Object, lines As Collection, pid As String, pid2 As String
    Dim cash As String, agg0 As Object, agg1 As Object, nV As Long, nR As Long, sav0 As Double, out0 As Double, ln As Object
    Dim rid As String, h As Object, msg As String, ids As Collection, errs As String, v As Variant, i As Long, found As Boolean
    Dim tdr As Currency, tcr As Currency, vol As String, sh As String
    Test_Step "field approval rules"
    Setting_Set "FieldEntryApproval", "1": Setting_Set "FieldApprovalAccountant", "0"
    Test_Check "collector waits", Fa_Required(ROLE_COLLECTOR), True
    Test_Check "admin posts at once", Fa_Required(ROLE_ADMIN), False
    Test_Check "accountant posts at once", Fa_Required(ROLE_ACCOUNTANT), False
    Setting_Set "FieldApprovalAccountant", "1"
    Test_Check "accountant waits when set", Fa_Required(ROLE_ACCOUNTANT), True
    Setting_Set "FieldApprovalAccountant", "0"
    Setting_Set "FieldEntryApproval", "0"
    Test_Check "approval off: collector posts", Fa_Required(ROLE_COLLECTOR), False
    Setting_Set "FieldEntryApproval", "1"

    Test_Step "field approval submit"
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    a = NewMember("Field Member", "01711000077")
    sid = Sav_FindAccount(a, "Compulsory")
    lid = TestLoan(a, 6000, 6, 0, Date - 40, Date - 10)
    cash = Acc_For("CASH")
    Set agg0 = Dash_Agg(Date)
    nV = Data_Count("tblVouchers"): nR = Data_Count("tblReceipts")
    sav0 = Sav_Balance(sid): out0 = Loan_OutstandingPrincipal(lid)
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Savings", 300, sid)
    lines.Add Rcpt_NewLine("Loan", 1000, lid)
    Set hdr = NewDict()
    hdr("ReceiptDate") = Date: hdr("MemberID") = a: hdr("PayMode") = "Cash"
    pid = Fa_Submit(hdr, lines, ROLE_COLLECTOR)
    Set h = Data_GetRecord("tblPendingReceipts", pid)
    Test_Check "pending: status", NzStr(h("Status")), FA_PENDING
    Test_Check "pending: total", NzNum(h("TotalAmount")), 1300
    Test_Check "pending: role kept", NzStr(h("SubmittedRole")), ROLE_COLLECTOR
    Test_Check "pending: no voucher", Data_Count("tblVouchers"), nV
    Test_Check "pending: no receipt", Data_Count("tblReceipts"), nR
    Set agg1 = Dash_Agg(Date)
    Test_Check "pending: dashboard cash unchanged", Dash_Bal(agg1, cash), Dash_Bal(agg0, cash)
    Test_Check "pending: ledger total unchanged", agg1("cbBal"), agg0("cbBal")
    Test_Check "pending: savings unchanged", Sav_Balance(sid), sav0
    Test_Check "pending: loan unchanged", Loan_OutstandingPrincipal(lid), out0
    v = Wf_Pending()
    If Not IsEmpty(v) Then
        For i = 0 To UBound(v, 1)
            If v(i, 0) = "COLL" And v(i, 1) = pid Then found = True
        Next i
    End If
    Test_Check "pending: in the approvals list", found, True
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Savings", 100, "NO-SUCH-ACC")
    Test_Check "pending: wrong account refused at once", SubmitFails(hdr, lines, msg), True

    Test_Step "field approval correct and approve"
    For Each ln In Fa_Lines(pid)
        If ln("LineType") = "Savings" Then Fa_SetLineAmount NzStr(ln("LineID")), 350, "typo 300 -> 350"
    Next ln
    Test_Check "corrected: new total", NzNum(Data_GetRecord("tblPendingReceipts", pid)("TotalAmount")), 1350
    For Each ln In Fa_Lines(pid)
        If ln("LineType") = "Savings" Then Test_Check "corrected: officer's figure kept", ln("OrigAmount"), 300
    Next ln
    Test_Check "corrected: still no voucher", Data_Count("tblVouchers"), nV
    rid = Fa_Approve(pid, "ok")
    Set h = Data_GetRecord("tblPendingReceipts", pid)
    Test_Check "approved: status", NzStr(h("Status")), FA_APPROVED
    Test_Check "approved: receipt linked", NzStr(h("ApprovedReceiptID")), rid
    Test_Check "approved: receipt total", NzNum(Data_GetRecord("tblReceipts", rid)("TotalAmount")), 1350
    Test_Check "approved: collected by the officer", NzStr(Data_GetRecord("tblReceipts", rid)("CollectedBy")), NzStr(h("SubmittedBy"))
    Set agg1 = Dash_Agg(Date)
    Test_Check "approved: dashboard cash up", Dash_Bal(agg1, cash), Dash_Bal(agg0, cash) + 1350
    Test_Check "approved: savings up", Sav_Balance(sid), sav0 + 350
    Test_Check "approved: loan down", Loan_OutstandingPrincipal(lid) < out0, True
    On Error Resume Next
    Err.Clear
    Fa_Approve pid
    Test_Check "approved twice refused", Err.Number <> 0, True
    On Error GoTo 0

    Test_Step "field approval reject"
    nV = Data_Count("tblVouchers"): sav0 = Sav_Balance(sid)
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Savings", 200, sid)
    pid2 = Fa_Submit(hdr, lines, ROLE_COLLECTOR)
    On Error Resume Next
    Err.Clear
    Fa_Reject pid2, ""
    Test_Check "reject needs a reason", Err.Number <> 0, True
    On Error GoTo 0
    Fa_Reject pid2, "wrong member"
    Test_Check "rejected: status", NzStr(Data_GetRecord("tblPendingReceipts", pid2)("Status")), FA_REJECTED
    Test_Check "rejected: no voucher", Data_Count("tblVouchers"), nV
    Test_Check "rejected: savings unchanged", Sav_Balance(sid), sav0

    Test_Step "field approval dashboard badge"
    pid2 = Fa_Submit(hdr, lines, ROLE_COLLECTOR)
    Dash_Refresh
    sh = ""
    On Error Resume Next
    sh = WS("shHome").Shapes("kpi_pending").TextFrame2.TextRange.Text
    On Error GoTo 0
    Test_Check "badge shows field work", InStr(1, sh, Split(T("dash.fieldwait"), " ")(0)) > 0, True

    Test_Step "field approval approve all"
    vol = Sav_FindAccount(a, "Voluntary")
    Set lines = New Collection
    If LenB(vol) = 0 Then
        lines.Add Rcpt_NewLine("Savings", 100, RCPT_NEWVOL)       ' opened when the Admin approves
    Else
        lines.Add Rcpt_NewLine("Savings", 100, vol)
    End If
    Fa_Submit hdr, lines, ROLE_COLLECTOR
    If LenB(vol) = 0 Then Test_Check "new voluntary: not opened while pending", LenB(Sav_FindAccount(a, "Voluntary")), 0
    Set ids = New Collection
    v = Fa_PendingRows()
    For i = 0 To UBound(v, 1)
        ids.Add CStr(v(i, 1))
    Next i
    Test_Check "approve all", Fa_ApproveMany(ids, errs), ids.Count
    Test_Check "approve all: no errors", errs, ""
    Test_Check "approve all: nothing left", Fa_PendingCount(), 0
    vol = Sav_FindAccount(a, "Voluntary")
    Test_Check "new voluntary: opened on approval", LenB(vol) > 0, True
    If LenB(vol) > 0 Then Test_Check "new voluntary: balance", Sav_Balance(vol) >= 100, True
    Post_TrialBalance Date, tdr, tcr
    Test_Check "field approval: trial balance", tdr = tcr, True
End Sub

' v2.2.0: System menu (Drive backup + licence), header refresh and bell, collected-today list.
Private Sub Test_HomeV22()
    Dim a As String, lid As String, rid As String, lnNo As String, s As Worksheet, r As Long, notes As Collection
    Dim it As Variant, okLines As Boolean, found As Boolean, i As Long, g As Variant, hadLogo As Boolean
    Set s = WS("shHome")
    Test_Step "v2.2 menus"
    For Each g In Split(Menu_Spec(), ";")
        If Left$(g, 10) = "grpSystem:" Then
            Test_Check "system menu has drive backup", InStr(g, "btnCloudBackup") > 0, True
            Test_Check "system menu has licence", InStr(g, "btnLicense") > 0, True
        End If
        If Left$(g, 11) = "grpSociety:" Then Test_Check "society menu without drive backup", InStr(g, "btnCloudBackup"), 0
        If Left$(g, 11) = "grpLicense:" Then Test_Check "help menu = guide only", Mid$(g, 12), "btnGuide"
    Next g
    Test_Check "licence button once", UBound(Split(Menu_Spec(), "btnLicense")), 1
    Test_Check "help group not called licence", T("rb.grpLicense") = T("rb.btnLicense"), False

    Test_Step "v2.2 collected today"
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    a = NewMember("Collected Today", "01711000088")
    lid = TestLoan(a, 5000, 5, 0, Date - 40, Date - 10)
    rid = PayLoan(a, lid, 700, Date)
    lnNo = NzStr(Data_GetRecord("tblLoans", lid)("LoanNo"))
    Dash_Refresh
    Test_Check "collected today counted", Val(s.Range("AG12").Value2) >= 1, True
    r = CLng(Val(s.Range("AG5").Value2))
    For i = 1 To 20
        If CStr(s.Cells(r + i, 3).Value2) = lnNo Then found = True: Exit For
    Next i
    Test_Check "collected list shows the loan", found, True
    If found Then Test_Check "collected list amount", Round(Val(s.Cells(r + i, 7).Value2), 2), 700
    Test_Check "collected list newest first", CStr(s.Cells(r + 1, 3).Value2), lnNo
    Test_Check "collected band under the due table", s.Shapes("dash_col_hdr").Top >= _
        s.Rows(CLng(Val(s.Range("AG1").Value2)) + CLng(Val(s.Range("AG2").Value2)) + 1).Top - 1, True
    Test_Check "collected table under its band", s.Rows(r).Top >= s.Shapes("dash_col_hdr").Top + s.Shapes("dash_col_hdr").Height - 1, True
    Test_Check "footer under the lists", s.Shapes("foot_band").Top > s.Rows(r + CLng(Val(s.Range("AG4").Value2))).Top, True
    Test_Check "more button only above 10", s.Shapes("dash_col_more").Visible = msoTrue, (Val(s.Range("AG12").Value2) > 10)
    Dash_ColMoreClick
    Test_Check "more: 20 rows", Val(s.Range("AG3").Value2), 20
    Dash_ColMoreClick
    Test_Check "fewer: 10 rows", Val(s.Range("AG3").Value2), 10
    Test_Check "no cloud line on the page", HasShapeOnHome("dash_cloud"), False

    Test_Step "v2.2 bell"
    Test_Check "bell button", HasShapeOnHome("hdr_bell"), True
    Test_Check "refresh button", HasShapeOnHome("hdr_refresh"), True
    Set notes = Home_Notes()
    okLines = True
    For Each it In notes
        If UBound(it) <> 4 Then okLines = False
        If InStr(",err,warn,ok,info,", "," & it(0) & ",") = 0 Then okLines = False
        If LenB(it(2)) = 0 Then okLines = False
    Next it
    Test_Check "notifications well formed", okLines, True
    Test_Check "product notifications well formed", Smoke_NoteLinesOK(App_NoteLines()), True
    Setting_Set "GDriveBackupEnabled", "1"
    Test_Check "drive backup in the bell", InStr(App_NoteLines(), vbTab & "btnCloudBackup") > 0, True
    Setting_Set "GDriveBackupEnabled", "0"
    Test_Check "bell empty when signed out", App_Notifications(""), ""
    Home_NotesRefresh
    Test_Check "bell count text", Smoke_BadText(s.Shapes("hdr_bellcnt").TextFrame2.TextRange.Text), False
    Test_Check "header buttons in the band", s.Shapes("hdr_bell").Top + s.Shapes("hdr_bell").Height <= s.Shapes("hdr_band").Height, True
    Test_Check "bell left of the date", s.Shapes("hdr_bell").Left + s.Shapes("hdr_bell").Width <= s.Shapes("hdr_date").Left, True
    Test_Check "refresh left of the bell", s.Shapes("hdr_refresh").Left + s.Shapes("hdr_refresh").Width <= s.Shapes("hdr_bell").Left, True
    Test_Check "title clear of the buttons", s.Shapes("hdr_title").Left + s.Shapes("hdr_title").Width <= s.Shapes("hdr_refresh").Left, True

    Test_Step "v2.2 refresh"
    gUIErrors = ""
    hadLogo = HasShapeOnHome("brand_logo_img")
    Home_Repair
    Test_Check "refresh: no errors", gUIErrors, ""
    Test_Check "refresh: six charts", s.ChartObjects.Count, 6
    Test_Check "refresh: bell again", HasShapeOnHome("hdr_bell"), True
    Test_Check "refresh: collected list again", Val(s.Range("AG12").Value2) >= 1, True
    Test_Check "refresh: logo picture kept", HasShapeOnHome("brand_logo_img"), hadLogo
End Sub

' Every line of an App_Notifications text: level, icon, title, text, action (tab separated).
Private Function Smoke_NoteLinesOK(ByVal txt As String) As Boolean
    Dim ln As Variant, p() As String
    Smoke_NoteLinesOK = True
    For Each ln In Split(txt, vbLf)
        If LenB(ln) > 0 Then
            p = Split(ln, vbTab)
            If UBound(p) <> 4 Then Smoke_NoteLinesOK = False: Exit Function
            If InStr(",err,warn,ok,info,", "," & p(0) & ",") = 0 Then Smoke_NoteLinesOK = False: Exit Function
        End If
    Next ln
End Function
