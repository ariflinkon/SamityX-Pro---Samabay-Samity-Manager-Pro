Attribute VB_Name = "modLoans"
'===============================================================================
' modLoans - apply -> committee approval (resolution no.) -> disburse -> schedule
' -> collect -> reschedule -> write-off. Guarantors. Ageing and PAR.
'
' Schedules (rate% is annual):
'   Flat:      SC = P x rate x months/12 (months = n x 12 / periods per year),
'              instalment = (P + SC)/n rounded to whole taka, last absorbs the rest.
'   Declining: i = rate / periods per year, EMI = P*i/(1-(1+i)^-n) rounded to taka,
'              interest each period on the remaining balance, last clears the balance.
'   Rate basis (v1.8.0): Annual = the rate is per year (above); Term = flat rate for the whole
'   loan: SC = P x rate (10% of 10,000 over 10 instalments = 1,000, instalment 1,100).
'   Periods per year: Monthly 12, Weekly 52, Daily 365. Due dates skip the off-days
'   (WeeklyHoliday + ExtraOffDay) and tblHolidays; a daily loan can be limited to chosen
'   collection weekdays (tblLoans.CollectDays "Sat,Sun,...").
'   Compulsory savings with the instalment (SavingsPerInst) is a schedule column of its own
'   and goes to the member's compulsory savings account, never to the loan.
' Payment allocation: penalties (oldest first), then per instalment (oldest first)
'   InterestFirst (Settings): service charge, principal, savings;
'   Ratio: the instalment's own proportions of service charge : principal : savings;
' then advance to the next instalments (savings only while the member is active).
' Service charge is recognised when collected (cash basis, credit 4102).
' Paid amounts on the schedule can always be rebuilt from receipts (Loan_Recalc),
' which is how a voided receipt is undone.
'===============================================================================
Option Explicit
Private mSA As Variant
Private mSIdx As Object

' Account roles (tblAccountMap); the names are kept so every caller stays unchanged.
Public Function ACC_LOAN() As String
    ACC_LOAN = Acc_For("LOAN_PRINCIPAL")
End Function

Public Function ACC_LOAN_FEE() As String
    ACC_LOAN_FEE = Acc_For("LOAN_FEE")
End Function

Public Function ACC_BADLOAN_FUND() As String
    ACC_BADLOAN_FUND = Acc_For("BADLOAN_FUND")
End Function

'--- Products ------------------------------------------------------------------
Public Function Loan_Product(ByVal productID As String) As Object
    Set Loan_Product = Data_GetRecord("tblLoanProducts", productID)
End Function

Public Function Loan_PeriodsPerYear(ByVal frequency As String) As Long
    Select Case frequency
        Case "Weekly": Loan_PeriodsPerYear = 52
        Case "Daily": Loan_PeriodsPerYear = 365
        Case Else: Loan_PeriodsPerYear = 12
    End Select
End Function

'--- Working days --------------------------------------------------------------
' Weekday code (WeekDay list: Sat..Fri) -> VBA weekday number (0 = none).
Public Function Loan_WeekdayNo(ByVal code As String) As Long
    Select Case code
        Case "Sun": Loan_WeekdayNo = vbSunday
        Case "Mon": Loan_WeekdayNo = vbMonday
        Case "Tue": Loan_WeekdayNo = vbTuesday
        Case "Wed": Loan_WeekdayNo = vbWednesday
        Case "Thu": Loan_WeekdayNo = vbThursday
        Case "Fri": Loan_WeekdayNo = vbFriday
        Case "Sat": Loan_WeekdayNo = vbSaturday
        Case Else: Loan_WeekdayNo = 0
    End Select
End Function

Public Function Loan_WeekdayCode(ByVal d As Date) As String
    Loan_WeekdayCode = Choose(Weekday(d), "Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat")
End Function

' Weekly off-days from Settings: WeeklyHoliday and ExtraOffDay.
Public Function Loan_IsOffDay(ByVal d As Date) As Boolean
    Dim w As Long
    w = Weekday(d)
    Loan_IsOffDay = (w = Loan_WeekdayNo(Setting_Get("WeeklyHoliday", "Fri"))) Or _
                    (w = Loan_WeekdayNo(Setting_Get("ExtraOffDay", "None")))
End Function

Public Function Loan_HolidaySet() As Object
    Dim a As Variant, i As Long, d As Object, cD As Long, cV As Long
    Set d = NewDict()
    a = Data_GetAll("tblHolidays")
    If Not IsEmpty(a) Then
        cD = Data_Col("tblHolidays", "HolidayDate"): cV = Data_Col("tblHolidays", "IsVoid")
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, cV)) = 0 And NzNum(a(i, cD)) > 0 Then d(CStr(CLng(NzNum(a(i, cD))))) = 1
        Next i
    End If
    Set Loan_HolidaySet = d
End Function

' Moves a date forward until it is not an off-day, not a listed holiday and (when given)
' one of the collection weekdays ("Sat,Sun,Mon").
Public Function Loan_NextWorkingDay(ByVal d As Date, Optional ByVal hol As Object = Nothing, _
                                    Optional ByVal collectDays As String = "") As Date
    Dim guard As Long, cd As String
    If hol Is Nothing Then Set hol = Loan_HolidaySet()
    cd = "," & Replace(collectDays, " ", "") & ","
    Do
        If Not (Loan_IsOffDay(d) Or hol.Exists(CStr(CLng(d)))) Then
            If Len(cd) <= 2 Or InStr(cd, "," & Loan_WeekdayCode(d) & ",") > 0 Then Exit Do
        End If
        d = d + 1
        guard = guard + 1
        If guard > 60 Then Exit Do
    Loop
    Loan_NextWorkingDay = d
End Function

' First due date after a disbursement date: weekly = next chosen weekday (at least 7 days on),
' monthly = the chosen day of next month, daily = next collection day.
Public Function Loan_FirstDue(ByVal fromDate As Date, ByVal frequency As String, Optional ByVal wkDay As String = "", _
                              Optional ByVal monthDay As Long = 0, Optional ByVal collectDays As String = "") As Date
    Dim d As Date, wn As Long, y As Long, m As Long
    Select Case frequency
        Case "Weekly"
            d = fromDate + 7
            wn = Loan_WeekdayNo(wkDay)
            If wn > 0 Then
                Do While Weekday(d) <> wn
                    d = d + 1
                Loop
            End If
        Case "Monthly"
            d = DateAdd("m", 1, fromDate)
            If monthDay >= 1 And monthDay <= 31 Then
                y = Year(d): m = Month(d)
                If monthDay > Day(DateSerial(y, m + 1, 0)) Then d = DateSerial(y, m + 1, 0) Else d = DateSerial(y, m, monthDay)
            End If
        Case Else
            d = fromDate + 1
    End Select
    Loan_FirstDue = Loan_NextWorkingDay(d, Nothing, IIf(frequency = "Daily", collectDays, ""))
End Function

'--- Schedule maths (pure; mirrored in tests/test_reference.py) -------------------
' Returns 1-based 2D array: (InstNo, DueDate, PrincipalDue, ServiceChargeDue, SavingsDue)
Public Function Loan_BuildSchedule(ByVal principal As Double, ByVal ratePct As Double, ByVal n As Long, _
                                   ByVal method As String, ByVal frequency As String, ByVal firstDue As Date, _
                                   Optional ByVal rateBasis As String = "Annual", Optional ByVal collectDays As String = "", _
                                   Optional ByVal savingsPerInst As Double = 0) As Variant
    Dim s() As Variant, ppy As Long, k As Long, hol As Object, d As Date, base As Date
    Dim scTotal As Double, inst As Double, scPart As Double, prPart As Double, sumPr As Double, sumSc As Double
    Dim i As Double, emi As Double, bal As Double, intr As Double
    If n < 1 Or principal <= 0 Then Exit Function
    ppy = Loan_PeriodsPerYear(frequency)
    Set hol = Loan_HolidaySet()
    If frequency <> "Daily" Then collectDays = ""
    ReDim s(1 To n, 1 To 5)
    ' due dates
    d = Loan_NextWorkingDay(firstDue, hol, collectDays)
    base = firstDue
    For k = 1 To n
        s(k, 1) = k
        If k > 1 Then
            Select Case frequency
                Case "Monthly": base = DateAdd("m", k - 1, firstDue)
                Case "Weekly": base = DateAdd("d", 7 * (k - 1), firstDue)
                Case Else: base = s(k - 1, 2) + 1
            End Select
            d = Loan_NextWorkingDay(base, hol, collectDays)
            If d <= s(k - 1, 2) Then d = Loan_NextWorkingDay(s(k - 1, 2) + 1, hol, collectDays)
        End If
        s(k, 2) = d
        s(k, 5) = RoundHalfUp(savingsPerInst, 2)
    Next k
    ' amounts
    If method = "Declining" Then
        i = ratePct / 100# / ppy
        If i = 0 Then
            emi = RoundTaka(principal / n)
        Else
            emi = RoundTaka(principal * i / (1 - (1 + i) ^ (-n)))
        End If
        bal = principal
        For k = 1 To n
            intr = RoundTaka(bal * i)
            If k < n Then prPart = emi - intr Else prPart = bal
            If prPart > bal Then prPart = bal
            If prPart < 0 Then prPart = 0
            s(k, 3) = prPart: s(k, 4) = intr
            bal = RoundHalfUp(bal - prPart, 2)
        Next k
    Else
        If rateBasis = "Term" Then
            scTotal = RoundTaka(principal * ratePct / 100#)                 ' flat rate for the whole loan
        Else
            scTotal = RoundTaka(principal * ratePct / 100# * (n * 12# / ppy) / 12#)
        End If
        inst = RoundTaka((principal + scTotal) / n)
        scPart = RoundTaka(scTotal / n)
        prPart = inst - scPart
        For k = 1 To n
            If k < n Then
                s(k, 3) = prPart: s(k, 4) = scPart
                sumPr = sumPr + prPart: sumSc = sumSc + scPart
            Else
                s(k, 3) = RoundHalfUp(principal - sumPr, 2): s(k, 4) = RoundHalfUp(scTotal - sumSc, 2)
            End If
        Next k
    End If
    Loan_BuildSchedule = s
End Function

'--- Application / approval / disbursement ---------------------------------------
' Returns "" when the member may take this loan, otherwise the reason.
Public Function Loan_Eligibility(ByVal memberID As String, ByVal productID As String, ByVal amount As Double, _
                                 ByVal n As Long, Optional ByVal exceptLoanID As String = "") As String
    Dim m As Object, p As Object, months As Long, ratio As Double, sav As Double, a As Variant, i As Long
    If Setting_Get("LoanFundEnabled", "1") <> "1" Then Loan_Eligibility = T("loan.err.disabled"): Exit Function
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Loan_Eligibility = T("mem.err.notfound"): Exit Function
    If NzStr(m("Status")) <> "Active" Then Loan_Eligibility = T("loan.err.inactive"): Exit Function
    Set p = Loan_Product(productID)
    If p Is Nothing Then Loan_Eligibility = T("loan.err.product"): Exit Function
    If NzNum(p("IsActive")) = 0 Then Loan_Eligibility = T("loan.err.product"): Exit Function
    If amount <= 0 Then Loan_Eligibility = T("rcpt.err.amount"): Exit Function
    If NzNum(p("MaxAmount")) > 0 And amount > NzNum(p("MaxAmount")) Then Loan_Eligibility = TF("loan.err.max", FmtMoney(p("MaxAmount"))): Exit Function
    If n < 1 Or (NzNum(p("MaxTenure")) > 0 And n > NzNum(p("MaxTenure"))) Then Loan_Eligibility = TF("loan.err.tenure", NzNum(p("MaxTenure"))): Exit Function
    months = DateDiff("m", CDate(m("AdmissionDate")), Date)
    If months < Val(Setting_Get("MinMembershipMonths", "0")) Then Loan_Eligibility = TF("loan.err.membership", Setting_Get("MinMembershipMonths")): Exit Function
    ratio = Loan_SavingsRatio(p)
    sav = Sav_MemberTotal(memberID)
    If ratio > 0 And sav < amount * ratio / 100# Then Loan_Eligibility = TF("loan.err.savings", ratio, FmtMoney(sav)): Exit Function
    If Setting_Get("OneOpenLoanOnly", "1") = "1" Then
        a = Data_Select("tblLoans", "MemberID", memberID)
        If Not IsEmpty(a) Then
            For i = 1 To UBound(a, 1)
                If NzStr(a(i, 1)) <> exceptLoanID Then
                    Select Case NzStr(a(i, Data_Col("tblLoans", "Status")))
                        Case "Applied", "Approved", "Active"
                            Loan_Eligibility = TF("loan.err.openloan", NzStr(a(i, Data_Col("tblLoans", "LoanNo")))): Exit Function
                    End Select
                End If
            Next i
        End If
    End If
End Function

' opts (optional Dictionary): Frequency, RateBasis, CollectDays, WeekDay, MonthDay, SavingsPerInst,
' LoanType, ProductDetails, MortgageDetails, OfficerID. Missing keys come from the product / member.
Public Function Loan_Apply(ByVal memberID As String, ByVal productID As String, ByVal amount As Double, _
                           ByVal n As Long, ByVal purpose As String, ByVal applyDate As Date, _
                           Optional ByVal opts As Object = Nothing) As String
    Dim msg As String, p As Object, d As Object, id As String, k As Variant
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    msg = Loan_Eligibility(memberID, productID, amount, n)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2601, , msg
    Set p = Loan_Product(productID)
    Set d = NewDict()
    d("LoanNo") = Seq_Next("DOC.LoanNo"): d("MemberID") = memberID: d("ProductID") = productID
    d("ApplyDate") = applyDate: d("AppliedAmount") = RoundTaka(amount)
    d("Method") = p("Method"): d("RatePct") = p("RatePct"): d("Frequency") = p("Frequency")
    d("Installments") = n: d("Purpose") = purpose: d("Status") = "Applied"
    d("RateBasis") = IIf(LenB(NzStr(p("RateBasis"))) = 0, "Annual", NzStr(p("RateBasis")))
    d("SavingsPerInst") = NzNum(p("SavingsPerInst"))
    d("LoanType") = IIf(LenB(NzStr(p("LoanType"))) = 0, "Cash", NzStr(p("LoanType")))
    d("OfficerID") = Mem_Officer(memberID)
    If Not opts Is Nothing Then
        For Each k In Array("Frequency", "RateBasis", "CollectDays", "WeekDay", "MonthDay", "SavingsPerInst", _
                            "LoanType", "ProductDetails", "MortgageDetails", "OfficerID")
            If opts.Exists(k) Then
                If LenB(NzStr(opts(k))) > 0 Then d(k) = opts(k)
            End If
        Next k
    End If
    If d("Method") = "Declining" And d("RateBasis") = "Term" Then Err.Raise vbObjectError + 2614, , T("loan.err.termdeclining")
    If NzNum(d("SavingsPerInst")) < 0 Then Err.Raise vbObjectError + 2615, , T("set.err.number")
    id = Data_Add("tblLoans", d)
    Audit_Log "CREATE", "Loan", id, NzStr(d("LoanNo")) & " applied " & amount
    Loan_Apply = id
End Function

' guarantorNo (v1.9.0): 1 = mandatory guarantor, 2 = optional one; 0 = next free number.
Public Function Loan_AddGuarantor(ByVal loanID As String, ByVal guarantorMemberID As String, ByVal name As String, _
                                  ByVal nid As String, ByVal mobile As String, ByVal relation As String, _
                                  ByVal address As String, Optional ByVal guarantorNo As Long = 0) As String
    Dim d As Object, l As Object
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If guarantorMemberID = NzStr(l("MemberID")) Then Err.Raise vbObjectError + 2603, , T("loan.err.selfguarantor")
    If LenB(guarantorMemberID) > 0 Then
        If Not Mem_IsActive(guarantorMemberID) Then Err.Raise vbObjectError + 2604, , T("loan.err.guarantorinactive")
        If LenB(name) = 0 Then name = Mem_Name(guarantorMemberID)
    End If
    If LenB(Trim$(name)) = 0 Then Err.Raise vbObjectError + 2605, , T("mem.err.name")
    Set d = NewDict()
    d("LoanID") = loanID: d("GuarantorMemberID") = guarantorMemberID: d("Name") = name
    d("NID") = ToAsciiDigits(nid): d("Mobile") = Mem_NormalizeMobile(mobile): d("Relation") = relation: d("Address") = address
    If guarantorNo <= 0 Then guarantorNo = Loan_GuarantorCount(loanID) + 1
    d("GuarantorNo") = guarantorNo
    Loan_AddGuarantor = Data_Add("tblGuarantors", d)
    Audit_Log "CREATE", "Guarantor", loanID, name
End Function

Public Function Loan_GuarantorCount(ByVal loanID As String) As Long
    Dim a As Variant
    a = Data_Select("tblGuarantors", "LoanID", loanID)
    If Not IsEmpty(a) Then Loan_GuarantorCount = UBound(a, 1)
End Function


'--- v1.9.0: guarantors (no. 1 mandatory, no. 2 optional) and two references ----------
' A party is a Dictionary. Guarantor: MemberID (a member guarantor) or Name, NID, Mobile,
' Relation, Address (an outside guarantor). Reference: Name, Mobile, Address. Address is
' always free text. Nothing in a block = "not given".

' Guarantors a loan of this product needs: Settings GuarantorMin (default 1) or the product's
' GuarantorsRequired, whichever is higher, never more than the two the application records.
Public Function Loan_GuarantorsNeeded(ByVal productID As String) As Long
    Dim p As Object, n As Long
    n = CLng(Val(Setting_Get("GuarantorMin", "1")))
    Set p = Loan_Product(productID)
    If Not p Is Nothing Then
        If NzNum(p("GuarantorsRequired")) > n Then n = CLng(NzNum(p("GuarantorsRequired")))
    End If
    If n > Loan_MaxGuarantors() Then n = Loan_MaxGuarantors()
    If n < 0 Then n = 0
    Loan_GuarantorsNeeded = n
End Function

Public Function Loan_MaxGuarantors() As Long
    Loan_MaxGuarantors = 2
End Function

Public Function Loan_MaxReferences() As Long
    Loan_MaxReferences = 2
End Function

Public Function Loan_RefsNeeded() As Long
    Dim n As Long
    n = CLng(Val(Setting_Get("LoanRefsRequired", "0")))
    If n > Loan_MaxReferences() Then n = Loan_MaxReferences()
    If n < 0 Then n = 0
    Loan_RefsNeeded = n
End Function

Public Function Loan_ReferenceCount(ByVal loanID As String) As Long
    Dim a As Variant
    a = Data_Select("tblLoanReferences", "LoanID", loanID)
    If Not IsEmpty(a) Then Loan_ReferenceCount = UBound(a, 1)
End Function

' True when nothing was typed in the block (the relation combo alone does not count).
Public Function Loan_PartyIsBlank(ByVal g As Object) As Boolean
    Dim k As Variant
    Loan_PartyIsBlank = True
    If g Is Nothing Then Exit Function
    For Each k In g.Keys
        If CStr(k) <> "Relation" Then
            If LenB(Trim$(NzStr(g(k)))) > 0 Then Loan_PartyIsBlank = False: Exit Function
        End If
    Next k
End Function

Private Function PartyVal(ByVal g As Object, ByVal k As String) As String
    If g Is Nothing Then Exit Function
    If g.Exists(k) Then PartyVal = Trim$(NzStr(g(k)))
End Function

' "" when guarantor no. `no` is complete, otherwise the message. A member guarantor needs only
' the member; an outside guarantor needs name, mobile and address.
Public Function Loan_CheckGuarantor(ByVal g As Object, ByVal borrowerID As String, ByVal no As Long) As String
    Dim gid As String, mob As String
    gid = PartyVal(g, "MemberID")
    If LenB(gid) > 0 Then
        If gid = borrowerID Then Loan_CheckGuarantor = T("loan.err.selfguarantor"): Exit Function
        If Not Mem_IsActive(gid) Then Loan_CheckGuarantor = T("loan.err.guarantorinactive"): Exit Function
        Exit Function
    End If
    If LenB(PartyVal(g, "Name")) = 0 Then Loan_CheckGuarantor = TF("loan.err.gfield", no, T("rpt.name")): Exit Function
    mob = Mem_NormalizeMobile(PartyVal(g, "Mobile"))
    If LenB(mob) = 0 Then Loan_CheckGuarantor = TF("loan.err.gfield", no, T("mem.Mobile")): Exit Function
    If Not Mem_MobileOK(mob) Then Loan_CheckGuarantor = TF("loan.err.gmobile", no): Exit Function
    If LenB(PartyVal(g, "Address")) = 0 Then Loan_CheckGuarantor = TF("loan.err.gfield", no, T("loan.address")): Exit Function
    If LenB(PartyVal(g, "NID")) > 0 Then
        If Not Mem_NidOK(PartyVal(g, "NID")) Then Loan_CheckGuarantor = TF("loan.err.gnid", no): Exit Function
    End If
End Function

' "" when reference no. `no` is usable (name and mobile; address optional).
Public Function Loan_CheckReference(ByVal r As Object, ByVal no As Long) As String
    Dim mob As String
    If LenB(PartyVal(r, "Name")) = 0 Then Loan_CheckReference = TF("loan.err.rfield", no, T("rpt.name")): Exit Function
    mob = Mem_NormalizeMobile(PartyVal(r, "Mobile"))
    If LenB(mob) = 0 Then Loan_CheckReference = TF("loan.err.rfield", no, T("mem.Mobile")): Exit Function
    If Not Mem_MobileOK(mob) Then Loan_CheckReference = TF("loan.err.rmobile", no): Exit Function
End Function

' Checks the whole application: guarantor 1 always (or as many as Loan_GuarantorsNeeded),
' guarantor 2 only when something was typed (or the product needs two), the same person
' not twice, references when given (or when Settings asks for them).
' where (out): 1 guarantor 1, 2 guarantor 2, 3 references - the tab to open on an error.
Public Function Loan_CheckParties(ByVal borrowerID As String, ByVal productID As String, ByVal g1 As Object, _
                                  ByVal g2 As Object, ByVal r1 As Object, ByVal r2 As Object, _
                                  Optional ByRef where As Long = 0) As String
    Dim need As Long, msg As String, nG As Long, nR As Long
    need = Loan_GuarantorsNeeded(productID)
    where = 1
    If Loan_PartyIsBlank(g1) Then
        If need >= 1 Then Loan_CheckParties = T("loan.err.g1required"): Exit Function
    Else
        msg = Loan_CheckGuarantor(g1, borrowerID, 1): If LenB(msg) > 0 Then Loan_CheckParties = msg: Exit Function
        nG = nG + 1
    End If
    If Loan_PartyIsBlank(g2) Then
        If need >= 2 Then where = 2: Loan_CheckParties = TF("loan.err.guarantors", need): Exit Function
    Else
        If Loan_PartyIsBlank(g1) Then Loan_CheckParties = T("loan.err.g1first"): Exit Function
        where = 2
        msg = Loan_CheckGuarantor(g2, borrowerID, 2): If LenB(msg) > 0 Then Loan_CheckParties = msg: Exit Function
        If SamePerson(g1, g2) Then Loan_CheckParties = T("loan.err.gsame"): Exit Function
        nG = nG + 1
    End If
    where = 3
    If Not Loan_PartyIsBlank(r1) Then
        msg = Loan_CheckReference(r1, 1): If LenB(msg) > 0 Then Loan_CheckParties = msg: Exit Function
        nR = nR + 1
    End If
    If Not Loan_PartyIsBlank(r2) Then
        msg = Loan_CheckReference(r2, 2): If LenB(msg) > 0 Then Loan_CheckParties = msg: Exit Function
        nR = nR + 1
    End If
    If nR < Loan_RefsNeeded() Then Loan_CheckParties = TF("loan.err.refs", Loan_RefsNeeded()): Exit Function
End Function

Private Function SamePerson(ByVal a As Object, ByVal b As Object) As Boolean
    If LenB(PartyVal(a, "MemberID")) > 0 Then
        SamePerson = (PartyVal(a, "MemberID") = PartyVal(b, "MemberID")): Exit Function
    End If
    If LenB(PartyVal(b, "MemberID")) > 0 Then Exit Function
    If LenB(PartyVal(a, "NID")) > 0 And ToAsciiDigits(PartyVal(a, "NID")) = ToAsciiDigits(PartyVal(b, "NID")) Then SamePerson = True: Exit Function
    SamePerson = (Mem_NormalizeMobile(PartyVal(a, "Mobile")) = Mem_NormalizeMobile(PartyVal(b, "Mobile")))
End Function

' Writes the guarantors and references of an application (new, or one still "Applied"):
' rows saved before are voided (kept for the audit) and the screen's rows added.
Public Sub Loan_SaveParties(ByVal loanID As String, ByVal g1 As Object, ByVal g2 As Object, _
                            ByVal r1 As Object, ByVal r2 As Object)
    Dim l As Object, msg As String, a As Variant, i As Long, d As Object, k As Long, r As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Applied" Then Err.Raise vbObjectError + 2606, , T("loan.err.state")
    msg = Loan_CheckParties(NzStr(l("MemberID")), NzStr(l("ProductID")), g1, g2, r1, r2)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2619, , msg
    a = Data_Select("tblGuarantors", "LoanID", loanID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1): Data_Void "tblGuarantors", NzStr(a(i, 1)): Next i
    End If
    a = Data_Select("tblLoanReferences", "LoanID", loanID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1): Data_Void "tblLoanReferences", NzStr(a(i, 1)): Next i
    End If
    If Not Loan_PartyIsBlank(g1) Then
        Loan_AddGuarantor loanID, PartyVal(g1, "MemberID"), PartyVal(g1, "Name"), PartyVal(g1, "NID"), PartyVal(g1, "Mobile"), _
                          PartyVal(g1, "Relation"), PartyVal(g1, "Address"), 1
    End If
    If Not Loan_PartyIsBlank(g2) Then
        Loan_AddGuarantor loanID, PartyVal(g2, "MemberID"), PartyVal(g2, "Name"), PartyVal(g2, "NID"), PartyVal(g2, "Mobile"), _
                          PartyVal(g2, "Relation"), PartyVal(g2, "Address"), 2
    End If
    For k = 1 To 2
        If k = 1 Then Set r = r1 Else Set r = r2
        If Not Loan_PartyIsBlank(r) Then
            Set d = NewDict()
            d("LoanID") = loanID: d("RefNo") = k: d("Name") = PartyVal(r, "Name")
            d("Mobile") = Mem_NormalizeMobile(PartyVal(r, "Mobile")): d("Address") = PartyVal(r, "Address")
            Data_Add "tblLoanReferences", d
            Audit_Log "CREATE", "LoanReference", loanID, d("Name")
        End If
    Next k
End Sub

' Application with its guarantors and references in one step: nothing is saved unless the
' parties are complete (guarantor 1 is mandatory).
Public Function Loan_ApplyWithParties(ByVal memberID As String, ByVal productID As String, ByVal amount As Double, _
                                      ByVal n As Long, ByVal purpose As String, ByVal applyDate As Date, _
                                      ByVal opts As Object, ByVal g1 As Object, ByVal g2 As Object, _
                                      ByVal r1 As Object, ByVal r2 As Object) As String
    Dim msg As String, id As String, en As Long, ed As String
    msg = Loan_CheckParties(memberID, productID, g1, g2, r1, r2)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2619, , msg
    id = Loan_Apply(memberID, productID, amount, n, purpose, applyDate, opts)
    On Error GoTo EH
    Loan_SaveParties id, g1, g2, r1, r2
    Loan_ApplyWithParties = id
    Exit Function
EH:
    en = Err.Number: ed = Err.Description
    On Error Resume Next
    Data_Void "tblLoans", id                       ' no half-saved application
    On Error GoTo 0
    Err.Raise en, , ed
End Function

' Guarantors and references of a loan for screens and reports: Dictionary "G1", "G2", "R1",
' "R2" -> Dictionary of the row (missing key = not given). Old rows without a number are
' numbered in the order they were added.
Public Function Loan_Parties(ByVal loanID As String) As Object
    Dim res As Object, a As Variant, i As Long, no As Long, used As Object, d As Object, c As Variant, cols As Variant
    Set res = NewDict(): Set used = NewDict()
    a = Data_Select("tblGuarantors", "LoanID", loanID)
    If Not IsEmpty(a) Then
        cols = Array("GuarantorMemberID", "Name", "NID", "Mobile", "Relation", "Address")
        For i = 1 To UBound(a, 1)
            no = CLng(NzNum(a(i, Data_Col("tblGuarantors", "GuarantorNo"))))
            If no <= 0 Or used.Exists(no) Then
                no = 1
                Do While used.Exists(no): no = no + 1: Loop
            End If
            used(no) = 1
            Set d = NewDict()
            For Each c In cols
                d(IIf(c = "GuarantorMemberID", "MemberID", CStr(c))) = a(i, Data_Col("tblGuarantors", CStr(c)))
            Next c
            Set res("G" & no) = d
        Next i
    End If
    a = Data_Select("tblLoanReferences", "LoanID", loanID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            no = CLng(NzNum(a(i, Data_Col("tblLoanReferences", "RefNo"))))
            If no < 1 Or no > Loan_MaxReferences() Then no = i
            Set d = NewDict()
            d("Name") = a(i, Data_Col("tblLoanReferences", "Name"))
            d("Mobile") = a(i, Data_Col("tblLoanReferences", "Mobile"))
            d("Address") = a(i, Data_Col("tblLoanReferences", "Address"))
            Set res("R" & no) = d
        Next i
    End If
    Set Loan_Parties = res
End Function

' Display name of a guarantor row (member number + name, or the outside name).
Public Function Loan_PartyName(ByVal g As Object) As String
    If g Is Nothing Then Exit Function
    If LenB(PartyVal(g, "MemberID")) > 0 Then
        Loan_PartyName = Mem_No(PartyVal(g, "MemberID")) & " " & Mem_Name(PartyVal(g, "MemberID"))
    Else
        Loan_PartyName = PartyVal(g, "Name")
    End If
End Function

Public Sub Loan_Approve(ByVal loanID As String, ByVal approvedAmount As Double, ByVal resolutionNo As String, _
                        ByVal approveDate As Date)
    Dim l As Object, p As Object, d As Object, msg As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Applied" Then Err.Raise vbObjectError + 2606, , T("loan.err.state")
    If Committee_On() And LenB(Trim$(resolutionNo)) = 0 Then Err.Raise vbObjectError + 2607, , T("shr.err.resolution")
    If approvedAmount <= 0 Or approvedAmount > NzNum(l("AppliedAmount")) Then Err.Raise vbObjectError + 2608, , T("loan.err.approved")
    Set p = Loan_Product(NzStr(l("ProductID")))
    If Loan_GuarantorCount(loanID) < Loan_GuarantorsNeeded(NzStr(l("ProductID"))) Then
        Err.Raise vbObjectError + 2609, , TF("loan.err.guarantors", Loan_GuarantorsNeeded(NzStr(l("ProductID"))))
    End If
    If Loan_ReferenceCount(loanID) < Loan_RefsNeeded() Then
        Err.Raise vbObjectError + 2618, , TF("loan.err.refs", Loan_RefsNeeded())
    End If
    msg = Loan_Eligibility(NzStr(l("MemberID")), NzStr(l("ProductID")), approvedAmount, CLng(l("Installments")), loanID)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2610, , msg
    Set d = NewDict()
    d("ApprovedAmount") = RoundTaka(approvedAmount): d("ResolutionNo") = Trim$(resolutionNo)
    d("ApproveDate") = approveDate: d("Status") = "Approved": d("ApprovedBy") = Sec_UserName()
    Data_Update "tblLoans", loanID, d
    Audit_Log "EDIT", "Loan", loanID, "approved " & approvedAmount & " res " & resolutionNo
End Sub

Public Sub Loan_Reject(ByVal loanID As String, ByVal note As String)
    Dim d As Object
    Set d = NewDict()
    d("Status") = "Rejected": d("Note") = note
    Data_Update "tblLoans", loanID, d
    Audit_Log "EDIT", "Loan", loanID, "rejected " & note
End Sub

' Disburse an approved loan: schedule + voucher (Dr loans, Cr cash, Cr processing fee).
Public Function Loan_Disburse(ByVal loanID As String, ByVal disburseDate As Date, ByVal firstDue As Date, _
                              ByVal cashAccount As String) As String
    Dim l As Object, p As Object, s As Variant, k As Long, recs As New Collection, d As Object
    Dim amt As Double, fee As Double, lines As Collection, vid As String, sid As String, lien As Double, ratio As Double
    Dim ins As Double
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Approved" Then Err.Raise vbObjectError + 2606, , T("loan.err.state")
    If firstDue <= disburseDate Then Err.Raise vbObjectError + 2611, , T("loan.err.firstdue")
    If Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    Set p = Loan_Product(NzStr(l("ProductID")))
    amt = NzNum(l("ApprovedAmount"))
    fee = Loan_FeeDue(loanID)                            ' processing fee less what was paid in advance
    ins = RoundTaka(amt * NzNum(p("InsuranceFeePct")) / 100#)
    If fee + ins >= amt Then Err.Raise vbObjectError + 2616, , T("loan.err.fees")
    s = Loan_BuildSchedule(amt, NzNum(l("RatePct")), CLng(l("Installments")), NzStr(l("Method")), NzStr(l("Frequency")), firstDue, _
                           Loan_RateBasis(l), NzStr(l("CollectDays")), NzNum(l("SavingsPerInst")))
    If IsEmpty(s) Then Err.Raise vbObjectError + 2612, , T("loan.err.schedule")
    If NzNum(l("SavingsPerInst")) > 0 And LenB(Sav_FindAccount(NzStr(l("MemberID")), "Compulsory")) = 0 Then
        Sav_Open NzStr(l("MemberID")), "Compulsory", 0, 0, 0, disburseDate
    End If

    Set lines = Post_NewLines()
    Post_AddLine lines, ACC_LOAN, amt, 0, NzStr(l("MemberID")), "Loan", loanID
    Post_AddLine lines, cashAccount, 0, amt - fee - ins
    If fee > 0 Then Post_AddLine lines, ACC_LOAN_FEE, 0, fee, NzStr(l("MemberID")), "Loan", loanID
    If ins > 0 Then Post_AddLine lines, Acc_For("INSURANCE_FUND"), 0, ins, NzStr(l("MemberID")), "Loan", loanID
    vid = Post_Voucher(VT_PAYMENT, disburseDate, TF("loan.narr.disburse", NzStr(l("LoanNo")), Mem_Name(NzStr(l("MemberID")))), _
                       "Loans", loanID, lines)
    For k = 1 To UBound(s, 1)
        Set d = NewDict()
        d("LoanID") = loanID: d("InstNo") = s(k, 1): d("DueDate") = s(k, 2)
        d("PrincipalDue") = s(k, 3): d("ServiceChargeDue") = s(k, 4)
        d("PaidPrincipal") = 0: d("PaidSC") = 0: d("PaidPenalty") = 0: d("Status") = "Due"
        d("SavingsDue") = s(k, 5): d("PaidSavings") = 0
        recs.Add d
    Next k
    Data_AddMany "tblLoanSchedule", recs
    Loan_InvalidateCache
    Set d = NewDict()
    d("DisburseDate") = disburseDate: d("DisbursedAmount") = amt: d("FirstDueDate") = firstDue
    d("InstallmentAmount") = s(1, 3) + s(1, 4) + s(1, 5): d("ProcessingFee") = fee + NzNum(l("FeePaid"))
    d("InsuranceFee") = ins: d("EndDate") = s(UBound(s, 1), 2): d("Status") = "Active"
    Data_Update "tblLoans", loanID, d
    ' lien on compulsory savings for the required savings ratio
    ratio = Loan_SavingsRatio(p)
    sid = Sav_FindAccount(NzStr(l("MemberID")), "Compulsory")
    If ratio > 0 And LenB(sid) > 0 Then
        lien = RoundTaka(amt * ratio / 100#)
        If lien > Sav_Balance(sid) Then lien = Sav_Balance(sid)
        Sav_SetLien sid, lien, loanID
    End If
    Audit_Log "EDIT", "Loan", loanID, "disbursed " & amt & " voucher " & vid
    Loan_Disburse = vid
End Function

'--- Schedule state --------------------------------------------------------------
' Index of the whole schedule table, built once (one pass over up to 200k rows) and
' dropped after every schedule write. LoanID -> "r1,r2,..." row numbers in mSA.

' Savings the member must hold, % of the loan. Settings > Rules "SavingsLoanRatioPct" is the
' society's switch: 0 turns the rule off for every loan type (v1.12.0: a loan type's own
' MinSavingsPct used to keep asking 25% after the setting was set to 0). Otherwise the loan type's
' own percentage, when it has one, comes first.
Public Function Loan_SavingsRatio(ByVal p As Object) As Double
    Dim s As Double
    s = Val(Setting_Get("SavingsLoanRatioPct", "0"))
    If s <= 0 Then Exit Function
    Loan_SavingsRatio = NzNum(p("MinSavingsPct"))
    If Loan_SavingsRatio <= 0 Then Loan_SavingsRatio = s
End Function

Public Sub Loan_InvalidateCache()
    Set mSIdx = Nothing
    mSA = Empty
End Sub

Private Sub SchedCache()
    Dim i As Long, cL As Long, cV As Long, k As String
    If Not mSIdx Is Nothing Then Exit Sub
    Set mSIdx = NewDict()
    mSA = Data_GetAll("tblLoanSchedule")
    If IsEmpty(mSA) Then Exit Sub
    cL = Data_Col("tblLoanSchedule", "LoanID"): cV = Data_Col("tblLoanSchedule", "IsVoid")
    For i = 1 To UBound(mSA, 1)
        If NzNum(mSA(i, cV)) = 0 Then
            k = NzStr(mSA(i, cL))
            If mSIdx.Exists(k) Then mSIdx(k) = mSIdx(k) & "," & i Else mSIdx(k) = CStr(i)
        End If
    Next i
End Sub

' Schedule rows of a loan sorted by InstNo: 1-based 2D array of all tblLoanSchedule columns.
Private Function SchedRows(ByVal loanID As String) As Variant
    Dim a() As Variant, rows() As String, i As Long, j As Long, k As Long, cN As Long, tmp As Variant, nc As Long, n As Long
    SchedCache
    If Not mSIdx.Exists(loanID) Then Exit Function
    rows = Split(mSIdx(loanID), ",")
    n = UBound(rows) + 1
    nc = UBound(mSA, 2)
    ReDim a(1 To n, 1 To nc)
    For i = 1 To n
        For j = 1 To nc: a(i, j) = mSA(CLng(rows(i - 1)), j): Next j
    Next i
    cN = Data_Col("tblLoanSchedule", "InstNo")
    For i = 2 To n
        For j = i To 2 Step -1
            If NzNum(a(j, cN)) >= NzNum(a(j - 1, cN)) Then Exit For
            For k = 1 To nc: tmp = a(j, k): a(j, k) = a(j - 1, k): a(j - 1, k) = tmp: Next k
        Next j
    Next i
    SchedRows = a
End Function

' Penalty assessed on one instalment as of a date (before deducting what was paid).
Private Function PenaltyFor(ByVal p As Object, ByVal dueDate As Double, ByVal unpaidInst As Double, ByVal asOf As Date) As Double
    If unpaidInst <= 0.001 Then Exit Function
    If CDbl(asOf) <= dueDate + NzNum(p("GraceDays")) Then Exit Function
    Select Case NzStr(p("PenaltyType"))
        Case "FlatPerInst": PenaltyFor = NzNum(p("PenaltyValue"))
        Case "PctOfOverdue": PenaltyFor = RoundTaka(unpaidInst * NzNum(p("PenaltyValue")) / 100#)
    End Select
End Function

' Plan a payment without writing anything. Returns Dictionary:
'   LoanID, Penalty, SC, Principal, Alloc (Collection of Array(SchedID, pen, sc, pr)), Error
Public Function Loan_PlanPayment(ByVal loanID As String, ByVal amount As Double, ByVal payDate As Date) As Object
    Dim res As Object, l As Object, p As Object, a As Variant, i As Long, rem_ As Double, x As Double
    Dim cId As Long, cDD As Long, cPD As Long, cSD As Long, cPP As Long, cPS As Long, cPN As Long, cVD As Long, cVP As Long
    Dim pen() As Double, sc() As Double, pr() As Double, sv() As Double, n As Long, unpaid As Double, maxPay As Double
    Dim alloc As Collection, withSav As Boolean, ratio As Boolean, rs As Double, rp As Double, rv As Double, tot As Double
    Dim cur As Long
    Set res = NewDict()
    res("LoanID") = loanID: res("Penalty") = 0#: res("SC") = 0#: res("Principal") = 0#: res("Savings") = 0#: res("Error") = ""
    Set alloc = New Collection
    Set res("Alloc") = alloc
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then res("Error") = T("loan.err.notfound"): Set Loan_PlanPayment = res: Exit Function
    If NzStr(l("Status")) <> "Active" Then res("Error") = T("loan.err.notactive"): Set Loan_PlanPayment = res: Exit Function
    Set p = Loan_Product(NzStr(l("ProductID")))
    a = SchedRows(loanID)
    If IsEmpty(a) Then res("Error") = T("loan.err.schedule"): Set Loan_PlanPayment = res: Exit Function
    withSav = Mem_IsActive(NzStr(l("MemberID")))          ' the savings part goes only to an active member
    ratio = (Setting_Get("AllocationMethod", "InterestFirst") = "Ratio")
    cId = 1
    cDD = Data_Col("tblLoanSchedule", "DueDate"): cPD = Data_Col("tblLoanSchedule", "PrincipalDue")
    cSD = Data_Col("tblLoanSchedule", "ServiceChargeDue"): cPP = Data_Col("tblLoanSchedule", "PaidPrincipal")
    cPS = Data_Col("tblLoanSchedule", "PaidSC"): cPN = Data_Col("tblLoanSchedule", "PaidPenalty")
    cVD = Data_Col("tblLoanSchedule", "SavingsDue"): cVP = Data_Col("tblLoanSchedule", "PaidSavings")
    n = UBound(a, 1)
    ReDim pen(1 To n): ReDim sc(1 To n): ReDim pr(1 To n): ReDim sv(1 To n)
    amount = RoundHalfUp(amount, 2)
    cur = CurrentInst(a, cPD, cSD, cPP, cPS)
    ' maximum payable = penalties due + all remaining SC + principal (+ savings of the remaining instalments)
    For i = 1 To n
        unpaid = NzNum(a(i, cPD)) + NzNum(a(i, cSD)) - NzNum(a(i, cPP)) - NzNum(a(i, cPS))
        x = PenaltyFor(p, NzNum(a(i, cDD)), unpaid, payDate) - NzNum(a(i, cPN))
        If x > 0 Then maxPay = maxPay + x
        maxPay = maxPay + unpaid
        If withSav And (NzNum(a(i, cDD)) <= CDbl(payDate) Or i = cur) Then maxPay = maxPay + SavLeft(a, i, cVD, cVP)
    Next i
    If amount > RoundHalfUp(maxPay, 2) + 0.001 Then
        res("Error") = TF("loan.err.overpay", FmtMoney(maxPay)): Set Loan_PlanPayment = res: Exit Function
    End If
    rem_ = amount
    ' 1. penalties, oldest first
    For i = 1 To n
        If rem_ <= 0 Then Exit For
        unpaid = NzNum(a(i, cPD)) + NzNum(a(i, cSD)) - NzNum(a(i, cPP)) - NzNum(a(i, cPS))
        x = PenaltyFor(p, NzNum(a(i, cDD)), unpaid, payDate) - NzNum(a(i, cPN))
        If x > 0 Then
            If x > rem_ Then x = rem_
            pen(i) = x: rem_ = RoundHalfUp(rem_ - x, 2)
        End If
    Next i
    ' 2. instalments oldest first (due ones, then in advance)
    For i = 1 To n
        If rem_ <= 0 Then Exit For
        rs = NzNum(a(i, cSD)) - NzNum(a(i, cPS)): If rs < 0 Then rs = 0
        rp = NzNum(a(i, cPD)) - NzNum(a(i, cPP)): If rp < 0 Then rp = 0
        rv = 0
        If withSav And (NzNum(a(i, cDD)) <= CDbl(payDate) Or i = cur) Then rv = SavLeft(a, i, cVD, cVP)
        tot = RoundHalfUp(rs + rp + rv, 2)
        If tot > 0 Then
            If ratio And rem_ < tot Then
                ' part payment in the instalment's own proportions; principal takes the rounding
                sc(i) = RoundHalfUp(rem_ * rs / tot, 2)
                sv(i) = RoundHalfUp(rem_ * rv / tot, 2)
                pr(i) = RoundHalfUp(rem_ - sc(i) - sv(i), 2)
                If pr(i) > rp Then sv(i) = RoundHalfUp(sv(i) + pr(i) - rp, 2): pr(i) = rp
                rem_ = 0
            Else
                x = rs: If x > rem_ Then x = rem_
                sc(i) = x: rem_ = RoundHalfUp(rem_ - x, 2)
                x = rp: If x > rem_ Then x = rem_
                pr(i) = x: rem_ = RoundHalfUp(rem_ - x, 2)
                x = rv: If x > rem_ Then x = rem_
                sv(i) = x: rem_ = RoundHalfUp(rem_ - x, 2)
            End If
        End If
    Next i
    For i = 1 To n
        If pen(i) + sc(i) + pr(i) + sv(i) > 0 Then
            alloc.Add Array(NzStr(a(i, cId)), pen(i), sc(i), pr(i), sv(i))
            res("Penalty") = res("Penalty") + pen(i)
            res("SC") = res("SC") + sc(i)
            res("Principal") = res("Principal") + pr(i)
            res("Savings") = res("Savings") + sv(i)
        End If
    Next i
    res("Penalty") = RoundHalfUp(res("Penalty"), 2): res("SC") = RoundHalfUp(res("SC"), 2)
    res("Principal") = RoundHalfUp(res("Principal"), 2): res("Savings") = RoundHalfUp(res("Savings"), 2)
    Set Loan_PlanPayment = res
End Function

' The savings part is taken for instalments already due (also when their principal and interest
' were paid earlier without it) and for the instalment being paid now (the first one whose principal
' or interest is open), never for instalments further ahead (early settlement pays no future savings).
Private Function CurrentInst(ByRef a As Variant, ByVal cPD As Long, ByVal cSD As Long, ByVal cPP As Long, ByVal cPS As Long) As Long
    Dim i As Long
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cPD)) + NzNum(a(i, cSD)) - NzNum(a(i, cPP)) - NzNum(a(i, cPS)) > 0.001 Then CurrentInst = i: Exit Function
    Next i
End Function

Private Function SavLeft(ByRef a As Variant, ByVal i As Long, ByVal cVD As Long, ByVal cVP As Long) As Double
    SavLeft = NzNum(a(i, cVD)) - NzNum(a(i, cVP))
    If SavLeft < 0 Then SavLeft = 0
End Function

' Writes a planned payment to the schedule; closes the loan when fully paid.
Public Sub Loan_ApplyPayment(ByVal plan As Object, ByVal payDate As Date, ByVal receiptID As String)
    Dim it As Variant, r As Object, d As Object
    For Each it In plan("Alloc")
        Set r = Data_GetRecord("tblLoanSchedule", CStr(it(0)))
        Set d = NewDict()
        d("PaidPenalty") = RoundHalfUp(NzNum(r("PaidPenalty")) + it(1), 2)
        d("PaidSC") = RoundHalfUp(NzNum(r("PaidSC")) + it(2), 2)
        d("PaidPrincipal") = RoundHalfUp(NzNum(r("PaidPrincipal")) + it(3), 2)
        If UBound(it) >= 4 Then d("PaidSavings") = RoundHalfUp(NzNum(r("PaidSavings")) + it(4), 2)
        d("PaidDate") = payDate
        If d("PaidSC") >= NzNum(r("ServiceChargeDue")) - 0.001 And d("PaidPrincipal") >= NzNum(r("PrincipalDue")) - 0.001 Then
            d("Status") = "Paid"
        Else
            d("Status") = "Partial"
        End If
        Data_Update "tblLoanSchedule", CStr(it(0)), d
    Next it
    Loan_InvalidateCache
    Loan_UpdateStatus plan("LoanID"), payDate
End Sub

' Closes a fully repaid loan (and releases the savings lien) or reopens it after a void.
Public Sub Loan_UpdateStatus(ByVal loanID As String, ByVal onDate As Date)
    Dim l As Object, d As Object, sid As String, outP As Double
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Sub
    outP = Loan_OutstandingPrincipal(loanID)
    Set d = NewDict()
    If NzStr(l("Status")) = "Active" And outP <= 0.001 And Loan_OutstandingSC(loanID) <= 0.001 Then
        d("Status") = "Closed": d("CloseDate") = onDate
        Data_Update "tblLoans", loanID, d
        sid = Sav_FindAccount(NzStr(l("MemberID")), "Compulsory")
        If LenB(sid) > 0 Then
            If Data_GetRecord("tblSavingsAcc", sid)("LienLoanID") = loanID Then Sav_SetLien sid, 0, ""
        End If
        Audit_Log "EDIT", "Loan", loanID, "closed"
    ElseIf NzStr(l("Status")) = "Closed" And outP > 0.001 Then
        d("Status") = "Active": d("CloseDate") = Empty
        Data_Update "tblLoans", loanID, d
        Audit_Log "EDIT", "Loan", loanID, "reopened after void"
    End If
End Sub

' Rebuilds the paid amounts of a loan schedule from its non-void receipts (used after a void).
Public Sub Loan_Recalc(ByVal loanID As String)
    Dim a As Variant, i As Long, d As Object, rec As Object, byRcpt As Object, order() As String, n As Long
    Dim k As Variant, plan As Object, rd As Object, j As Long, tmp As String
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Sub
    For i = 1 To UBound(a, 1)
        Set d = NewDict()
        d("PaidPrincipal") = 0: d("PaidSC") = 0: d("PaidPenalty") = 0: d("PaidSavings") = 0: d("PaidDate") = Empty: d("Status") = "Due"
        Data_Update "tblLoanSchedule", NzStr(a(i, 1)), d
    Next i
    Loan_InvalidateCache
    ' reopen first so plans are accepted
    Set rec = Data_GetRecord("tblLoans", loanID)
    If NzStr(rec("Status")) = "Closed" Then
        Set d = NewDict(): d("Status") = "Active": d("CloseDate") = Empty
        Data_Update "tblLoans", loanID, d
    End If
    Set byRcpt = NewDict()
    a = Data_Select("tblReceiptLines", "RefID", loanID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Select Case NzStr(a(i, Data_Col("tblReceiptLines", "LineType")))
                Case "LoanPrincipal", "LoanSC", "Penalty", "LoanSavings"
                    k = NzStr(a(i, Data_Col("tblReceiptLines", "ReceiptID")))
                    byRcpt(k) = NzNum(byRcpt(k)) + NzNum(a(i, Data_Col("tblReceiptLines", "Amount")))
            End Select
        Next i
    End If
    If byRcpt.Count > 0 Then
        ReDim order(1 To byRcpt.Count)
        For Each k In byRcpt.Keys
            Set rd = Data_GetRecord("tblReceipts", CStr(k))
            n = n + 1
            order(n) = Format$(CDate(rd("ReceiptDate")), "yyyymmdd") & "|" & NzStr(rd("ReceiptNo")) & "|" & CStr(k)
        Next k
        For i = 2 To n
            For j = i To 2 Step -1
                If order(j) >= order(j - 1) Then Exit For
                tmp = order(j): order(j) = order(j - 1): order(j - 1) = tmp
            Next j
        Next i
        For i = 1 To n
            k = Split(order(i), "|")(2)
            Set rd = Data_GetRecord("tblReceipts", CStr(k))
            Set plan = Loan_PlanPayment(loanID, byRcpt(k), CDate(rd("ReceiptDate")))
            If LenB(NzStr(plan("Error"))) = 0 Then Loan_ApplyPayment plan, CDate(rd("ReceiptDate")), CStr(k)
        Next i
    End If
    Loan_UpdateStatus loanID, Date
End Sub

'--- Figures ---------------------------------------------------------------------
Public Function Loan_OutstandingPrincipal(ByVal loanID As String) As Double
    Dim a As Variant, i As Long
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Loan_OutstandingPrincipal = Loan_OutstandingPrincipal + NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) _
            - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal")))
    Next i
    Loan_OutstandingPrincipal = RoundHalfUp(Loan_OutstandingPrincipal, 2)
End Function

Public Function Loan_OutstandingSC(ByVal loanID As String) As Double
    Dim a As Variant, i As Long
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Loan_OutstandingSC = Loan_OutstandingSC + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) _
            - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC")))
    Next i
    Loan_OutstandingSC = RoundHalfUp(Loan_OutstandingSC, 2)
End Function

' Amount due now: unpaid penalties + unpaid SC/principal of instalments due on or before asOf.
Public Function Loan_DueNow(ByVal loanID As String, ByVal asOf As Date) As Double
    Dim l As Object, p As Object, a As Variant, i As Long, unpaid As Double, x As Double, withSav As Boolean
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Function
    If NzStr(l("Status")) <> "Active" Then Exit Function
    Set p = Loan_Product(NzStr(l("ProductID")))
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    withSav = Mem_IsActive(NzStr(l("MemberID")))
    For i = 1 To UBound(a, 1)
        unpaid = NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) _
               - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal"))) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC")))
        If NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate"))) <= CDbl(asOf) Then
            x = PenaltyFor(p, NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate"))), unpaid, asOf) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPenalty")))
            If x > 0 Then Loan_DueNow = Loan_DueNow + x
            If unpaid > 0 Then Loan_DueNow = Loan_DueNow + unpaid
            If withSav Then Loan_DueNow = Loan_DueNow + SavLeft(a, i, Data_Col("tblLoanSchedule", "SavingsDue"), Data_Col("tblLoanSchedule", "PaidSavings"))
        End If
    Next i
    Loan_DueNow = RoundHalfUp(Loan_DueNow, 2)
End Function

' Everything needed to close the loan today: penalties due + all remaining SC + principal
' (+ the savings part of instalments already due and of the current one, while the member is active).
Public Function Loan_PayoffAmount(ByVal loanID As String, ByVal onDate As Date) As Double
    Dim l As Object, p As Object, a As Variant, i As Long, unpaid As Double, x As Double, tot As Double
    Dim withSav As Boolean, cur As Long, cPD As Long, cSD As Long, cPP As Long, cPS As Long, cDD As Long
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Function
    Set p = Loan_Product(NzStr(l("ProductID")))
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    withSav = Mem_IsActive(NzStr(l("MemberID")))
    cPD = Data_Col("tblLoanSchedule", "PrincipalDue"): cSD = Data_Col("tblLoanSchedule", "ServiceChargeDue")
    cPP = Data_Col("tblLoanSchedule", "PaidPrincipal"): cPS = Data_Col("tblLoanSchedule", "PaidSC")
    cDD = Data_Col("tblLoanSchedule", "DueDate")
    cur = CurrentInst(a, cPD, cSD, cPP, cPS)
    For i = 1 To UBound(a, 1)
        unpaid = NzNum(a(i, cPD)) + NzNum(a(i, cSD)) - NzNum(a(i, cPP)) - NzNum(a(i, cPS))
        x = PenaltyFor(p, NzNum(a(i, cDD)), unpaid, onDate) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPenalty")))
        If x > 0 Then tot = tot + x
        If unpaid > 0 Then tot = tot + unpaid
        If withSav And (NzNum(a(i, cDD)) <= CDbl(onDate) Or i = cur) Then
            tot = tot + SavLeft(a, i, Data_Col("tblLoanSchedule", "SavingsDue"), Data_Col("tblLoanSchedule", "PaidSavings"))
        End If
    Next i
    Loan_PayoffAmount = RoundHalfUp(tot, 2)
End Function

' Days the oldest unpaid due instalment is late (0 = not overdue) and the overdue amount.
Public Function Loan_DaysOverdue(ByVal loanID As String, ByVal asOf As Date, Optional ByRef overdueAmt As Double) As Long
    Dim a As Variant, i As Long, unpaid As Double, dd As Double
    overdueAmt = 0
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        dd = NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate")))
        unpaid = NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) _
               - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal"))) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC")))
        If dd < CDbl(asOf) And unpaid > 0.001 Then
            overdueAmt = overdueAmt + unpaid
            If Loan_DaysOverdue = 0 Then Loan_DaysOverdue = CLng(CDbl(asOf) - dd)
        End If
    Next i
End Function

' Ageing bucket 0..4: current, 1..AgeLimit1, ..AgeLimit2, ..AgeLimit3, more (Settings; default
' 30 / 90 / 180 days, the steps the report labels always showed).
Public Function Loan_AgeLimit(ByVal k As Long) As Long
    Loan_AgeLimit = CLng(Val(Setting_Get("AgeLimit" & k, CStr(Choose(k, 30, 90, 180)))))
End Function

Public Function Loan_AgeBucket(ByVal days As Long) As Long
    If days <= 0 Then
        Loan_AgeBucket = 0
    ElseIf days <= Loan_AgeLimit(1) Then
        Loan_AgeBucket = 1
    ElseIf days <= Loan_AgeLimit(2) Then
        Loan_AgeBucket = 2
    ElseIf days <= Loan_AgeLimit(3) Then
        Loan_AgeBucket = 3
    Else
        Loan_AgeBucket = 4
    End If
End Function

' Report / chart label of an ageing bucket, built from the limits in Settings.
Public Function Loan_BucketLabel(ByVal b As Long) As String
    Select Case b
        Case 0: Loan_BucketLabel = T("rpt.bucket0")
        Case 1: Loan_BucketLabel = TF("rpt.bucketrange", 1, Loan_AgeLimit(1))
        Case 2: Loan_BucketLabel = TF("rpt.bucketrange", Loan_AgeLimit(1) + 1, Loan_AgeLimit(2))
        Case 3: Loan_BucketLabel = TF("rpt.bucketrange", Loan_AgeLimit(2) + 1, Loan_AgeLimit(3))
        Case Else: Loan_BucketLabel = TF("rpt.bucketover", Loan_AgeLimit(3))
    End Select
End Function

' Bad / overdue loan (dashboard and defaulter list): an active loan with a balance that is past its
' last instalment date, or has had no payment for OverdueNoPayDays (Settings) while something is due.
' days = how late the oldest unpaid due instalment is (for the ageing groups).
Public Function Loan_IsBad(ByVal loanID As String, ByVal asOf As Date, ByRef days As Long, ByRef outP As Double) As Boolean
    Dim l As Object, a As Variant, i As Long, lastPay As Double, endD As Double, od As Double, cPD As Long, cDD As Long
    Set l = Data_GetRecord("tblLoans", loanID)
    days = 0: outP = 0
    If l Is Nothing Then Exit Function
    If NzStr(l("Status")) <> "Active" Then Exit Function
    outP = Loan_OutstandingPrincipal(loanID)
    days = Loan_DaysOverdue(loanID, asOf, od)
    If outP <= 0.001 Or days <= 0 Then Exit Function
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    cPD = Data_Col("tblLoanSchedule", "PaidDate"): cDD = Data_Col("tblLoanSchedule", "DueDate")
    lastPay = NzNum(l("DisburseDate"))
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cPD)) > lastPay Then lastPay = NzNum(a(i, cPD))
        If NzNum(a(i, cDD)) > endD Then endD = NzNum(a(i, cDD))
    Next i
    Loan_IsBad = (CDbl(asOf) > endD) Or (CDbl(asOf) - lastPay > Val(Setting_Get("OverdueNoPayDays", "30")))
End Function

Public Function Loan_RateBasis(ByVal l As Object) As String
    Loan_RateBasis = NzStr(l("RateBasis"))
    If LenB(Loan_RateBasis) = 0 Then Loan_RateBasis = "Annual"
End Function

'--- Processing fee before disbursement -----------------------------------------------
' Full processing fee of a loan (approved amount, else applied amount, x product %).
Public Function Loan_FeeTotal(ByVal loanID As String) As Double
    Dim l As Object, p As Object, amt As Double
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Function
    Set p = Loan_Product(NzStr(l("ProductID")))
    amt = NzNum(l("ApprovedAmount"))
    If amt <= 0 Then amt = NzNum(l("AppliedAmount"))
    Loan_FeeTotal = RoundTaka(amt * NzNum(p("ProcessingFeePct")) / 100#)
End Function

' Fee still to take at disbursement.
Public Function Loan_FeeDue(ByVal loanID As String) As Double
    Dim l As Object
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Exit Function
    Loan_FeeDue = Loan_FeeTotal(loanID) - NzNum(l("FeePaid"))
    If Loan_FeeDue < 0 Then Loan_FeeDue = 0
End Function

' "" when the fee may be collected now, else the reason (receipt line LoanFee).
Public Function Loan_FeeCheck(ByVal loanID As String, ByVal amount As Double) As String
    Dim l As Object
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Loan_FeeCheck = T("loan.err.notfound"): Exit Function
    Select Case NzStr(l("Status"))
        Case "Applied", "Approved"
        Case Else: Loan_FeeCheck = T("loan.err.feestate"): Exit Function
    End Select
    If amount > Loan_FeeDue(loanID) + 0.001 Then Loan_FeeCheck = TF("loan.err.feemax", FmtMoney(Loan_FeeDue(loanID)))
End Function

' FeePaid rebuilt from the non-void receipt lines (after a receipt or a void).
Public Sub Loan_RecalcFeePaid(ByVal loanID As String)
    Dim a As Variant, i As Long, tt As Double, d As Object
    a = Data_Select("tblReceiptLines", "RefID", loanID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblReceiptLines", "LineType"))) = "LoanFee" Then tt = tt + NzNum(a(i, Data_Col("tblReceiptLines", "Amount")))
        Next i
    End If
    Set d = NewDict()
    d("FeePaid") = RoundHalfUp(tt, 2)
    Data_Update "tblLoans", loanID, d
End Sub

' Last instalment due date of a loan (EndDate, or from the schedule for loans made before v1.8.0).
Public Function Loan_EndDate(ByVal loanID As String) As Variant
    Dim a As Variant, i As Long, m As Double
    a = SchedRows(loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate"))) > m Then m = NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate")))
    Next i
    If m > 0 Then Loan_EndDate = CDate(m)
End Function

' Savings part paid with instalments (all loans of a member, or all loans when memberID = "").
Public Function Loan_SavingsCollected(Optional ByVal memberID As String = "") As Double
    Dim a As Variant, i As Long, cT As Long, cA As Long, cV As Long, cR As Long, l As Object
    a = Data_GetAll("tblReceiptLines")
    If IsEmpty(a) Then Exit Function
    cT = Data_Col("tblReceiptLines", "LineType"): cA = Data_Col("tblReceiptLines", "Amount")
    cV = Data_Col("tblReceiptLines", "IsVoid"): cR = Data_Col("tblReceiptLines", "RefID")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And NzStr(a(i, cT)) = "LoanSavings" Then
            If LenB(memberID) = 0 Then
                Loan_SavingsCollected = Loan_SavingsCollected + NzNum(a(i, cA))
            Else
                Set l = Data_GetRecord("tblLoans", NzStr(a(i, cR)))
                If Not l Is Nothing Then
                    If NzStr(l("MemberID")) = memberID Then Loan_SavingsCollected = Loan_SavingsCollected + NzNum(a(i, cA))
                End If
            End If
        End If
    Next i
End Function

' Portfolio: outstanding principal total, PAR30 %, and outstanding by ageing bucket (0..4).
Public Function Loan_Portfolio(ByVal asOf As Date, ByRef buckets() As Double) As Double
    Dim a As Variant, i As Long, outP As Double, tot As Double, par As Double, days As Long, od As Double
    ReDim buckets(0 To 4)
    a = Data_Select("tblLoans", "Status", "Active")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        outP = Loan_OutstandingPrincipal(NzStr(a(i, 1)))
        days = Loan_DaysOverdue(NzStr(a(i, 1)), asOf, od)
        buckets(Loan_AgeBucket(days)) = buckets(Loan_AgeBucket(days)) + outP
        tot = tot + outP
        If days > Loan_AgeLimit(1) Then par = par + outP
    Next i
    If tot > 0 Then Loan_Portfolio = RoundHalfUp(par / tot * 100#, 2)
End Function

Public Function Loan_TotalOutstanding() As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblLoans", "Status", "Active")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Loan_TotalOutstanding = Loan_TotalOutstanding + Loan_OutstandingPrincipal(NzStr(a(i, 1)))
    Next i
End Function

'--- Reschedule / write-off --------------------------------------------------------
' Moves the outstanding principal to a new loan with a new schedule (journal 1201 -> 1201).
' Unpaid service charge and penalties of the old loan lapse (cash basis: never booked).
Public Function Loan_Reschedule(ByVal loanID As String, ByVal n As Long, ByVal ratePct As Double, _
                                ByVal firstDue As Date, ByVal resolutionNo As String, ByVal onDate As Date) As String
    Dim l As Object, outP As Double, d As Object, newID As String, lines As Collection, s As Variant, k As Long
    Dim recs As New Collection
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Active" Then Err.Raise vbObjectError + 2606, , T("loan.err.state")
    If Committee_On() And LenB(Trim$(resolutionNo)) = 0 Then Err.Raise vbObjectError + 2607, , T("shr.err.resolution")
    If n < 1 Or firstDue <= onDate Then Err.Raise vbObjectError + 2611, , T("loan.err.firstdue")
    outP = Loan_OutstandingPrincipal(loanID)
    If outP <= 0 Then Err.Raise vbObjectError + 2613, , T("loan.err.nothing")
    Set d = NewDict()
    d("LoanNo") = Seq_Next("DOC.LoanNo"): d("MemberID") = l("MemberID"): d("ProductID") = l("ProductID")
    d("ApplyDate") = onDate: d("AppliedAmount") = outP: d("ApprovedAmount") = outP: d("ResolutionNo") = resolutionNo
    d("ApproveDate") = onDate: d("DisburseDate") = onDate: d("DisbursedAmount") = outP: d("Method") = l("Method")
    d("RatePct") = ratePct: d("Frequency") = l("Frequency"): d("Installments") = n: d("FirstDueDate") = firstDue
    d("Purpose") = l("Purpose"): d("Status") = "Active": d("ParentLoanID") = loanID
    d("RateBasis") = Loan_RateBasis(l): d("CollectDays") = l("CollectDays"): d("WeekDay") = l("WeekDay")
    d("MonthDay") = l("MonthDay"): d("SavingsPerInst") = l("SavingsPerInst"): d("LoanType") = l("LoanType")
    d("OfficerID") = l("OfficerID"): d("ApprovedBy") = Sec_UserName()
    newID = Data_Add("tblLoans", d)
    s = Loan_BuildSchedule(outP, ratePct, n, NzStr(l("Method")), NzStr(l("Frequency")), firstDue, Loan_RateBasis(l), _
                           NzStr(l("CollectDays")), NzNum(l("SavingsPerInst")))
    For k = 1 To UBound(s, 1)
        Set d = NewDict()
        d("LoanID") = newID: d("InstNo") = s(k, 1): d("DueDate") = s(k, 2)
        d("PrincipalDue") = s(k, 3): d("ServiceChargeDue") = s(k, 4)
        d("PaidPrincipal") = 0: d("PaidSC") = 0: d("PaidPenalty") = 0: d("Status") = "Due"
        d("SavingsDue") = s(k, 5): d("PaidSavings") = 0
        recs.Add d
    Next k
    Data_AddMany "tblLoanSchedule", recs
    Loan_InvalidateCache
    Set d = NewDict(): d("InstallmentAmount") = s(1, 3) + s(1, 4) + s(1, 5): d("EndDate") = s(UBound(s, 1), 2)
    Data_Update "tblLoans", newID, d
    Set lines = Post_NewLines()
    Post_AddLine lines, ACC_LOAN, outP, 0, NzStr(l("MemberID")), "Loan", newID
    Post_AddLine lines, ACC_LOAN, 0, outP, NzStr(l("MemberID")), "Loan", loanID
    Post_Voucher VT_JOURNAL, onDate, TF("loan.narr.reschedule", NzStr(l("LoanNo")), resolutionNo), "Loans", newID, lines
    Set d = NewDict(): d("Status") = "Rescheduled": d("CloseDate") = onDate: d("Note") = "-> " & newID
    Data_Update "tblLoans", loanID, d
    Audit_Log "EDIT", "Loan", loanID, "rescheduled to " & newID & " res " & resolutionNo
    Loan_Reschedule = newID
End Function

' Write off the outstanding principal against the bad/doubtful loan fund (resolution required).
Public Function Loan_WriteOff(ByVal loanID As String, ByVal resolutionNo As String, ByVal onDate As Date) As String
    Dim l As Object, outP As Double, lines As Collection, vid As String, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2600, , T("post.err.licence")
    Set l = Data_GetRecord("tblLoans", loanID)
    If l Is Nothing Then Err.Raise vbObjectError + 2602, , T("loan.err.notfound")
    If NzStr(l("Status")) <> "Active" Then Err.Raise vbObjectError + 2606, , T("loan.err.state")
    If Committee_On() And LenB(Trim$(resolutionNo)) = 0 Then Err.Raise vbObjectError + 2607, , T("shr.err.resolution")
    outP = Loan_OutstandingPrincipal(loanID)
    If outP <= 0 Then Err.Raise vbObjectError + 2613, , T("loan.err.nothing")
    Set lines = Post_NewLines()
    Post_AddLine lines, ACC_BADLOAN_FUND, outP, 0
    Post_AddLine lines, ACC_LOAN, 0, outP, NzStr(l("MemberID")), "Loan", loanID
    vid = Post_Voucher(VT_JOURNAL, onDate, TF("loan.narr.writeoff", NzStr(l("LoanNo")), resolutionNo), "Loans", loanID, lines)
    Set d = NewDict()
    d("Status") = "WrittenOff": d("WriteOffDate") = onDate: d("WriteOffResolution") = resolutionNo: d("CloseDate") = onDate
    Data_Update "tblLoans", loanID, d
    Audit_Log "EDIT", "Loan", loanID, "written off " & outP & " res " & resolutionNo
    Loan_WriteOff = vid
End Function

Public Function Loan_MemberOutstanding(ByVal memberID As String) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblLoans", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then Loan_MemberOutstanding = Loan_MemberOutstanding + Loan_OutstandingPrincipal(NzStr(a(i, 1)))
    Next i
End Function

' Active loans of a member: 0-based 2D (LoanID, LoanNo, outstanding principal text, due now text)
Public Function Loan_MemberLoans(ByVal memberID As String, ByVal asOf As Date) As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant
    a = Data_Select("tblLoans", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 3)
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then
            r(n, 0) = NzStr(a(i, 1)): r(n, 1) = NzStr(a(i, Data_Col("tblLoans", "LoanNo")))
            r(n, 2) = FmtMoney(Loan_OutstandingPrincipal(r(n, 0)), False)
            r(n, 3) = FmtMoney(Loan_DueNow(r(n, 0), asOf), False)
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant, j As Long
    ReDim o(0 To n - 1, 0 To 3)
    For i = 0 To n - 1
        For j = 0 To 3: o(i, j) = r(i, j): Next j
    Next i
    Loan_MemberLoans = o
End Function
