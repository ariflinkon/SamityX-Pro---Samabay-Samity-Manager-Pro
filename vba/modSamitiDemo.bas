Attribute VB_Name = "modSamitiDemo"
'===============================================================================
' modSamitiDemo - sample data for the customer demo copy (build -Demo only).
' Uses the normal services, so every posting is a real balanced voucher. Needs a
' writable licence at build time; otherwise the demo copy is built empty and the
' build log says so.
'===============================================================================
Option Explicit

Public Function App_DemoSeed() As String
    Dim names As Variant, i As Long, id As String, ids As New Collection, hdr As Object, lines As Collection
    Dim sid As String, lid As String, d As Date, u As Object, areaID As String, a As Object, st As tAppState
    Dim colID As String, o As Object, did As String
    On Error GoTo EH
    If Not Lic_CanWrite() Then App_DemoSeed = "skipped: activate a trial key on the build PC to create demo data": Exit Function
    st = AppBegin()                                   ' one calculation/screen cycle for the whole seed
    Setting_Set "OrgName_bn", ChrW$(&H9A1) & ChrW$(&H9C7) & ChrW$(&H9AE) & ChrW$(&H9CB) & " " & ChrW$(&H9B8) & ChrW$(&H9AE) & ChrW$(&H9AC) & ChrW$(&H9BE) & ChrW$(&H9AF) & ChrW$(&H9BC) & " " & ChrW$(&H9B8) & ChrW$(&H9AE) & ChrW$(&H9BF) & ChrW$(&H9A4) & ChrW$(&H9BF)
    Setting_Set "OrgName_en", "Demo Cooperative Society Ltd."
    Setting_Set "RegNo", "DEMO-123"
    Setting_Set "SocietyType", "COLONY"
    Setting_Set "MinMembershipMonths", "0"
    Set a = NewDict()
    a("AreaName") = "Block A": a("IsActive") = 1
    areaID = Data_Add("tblAreas", a)
    names = Array("Abdul Karim", "Rahima Begum", "Shafiqul Islam", "Nasrin Akter", "Jamal Uddin", "Farhana Yasmin", _
                  "Mizanur Rahman", "Taslima Khatun", "Habibur Rahman", "Shirin Sultana", "Kamal Hossain", "Rokeya Begum")
    For i = 0 To UBound(names)
        Set a = NewDict()
        a("NameBn") = names(i): a("NameEn") = names(i): a("FatherOrHusband") = "Demo Father"
        a("Mobile") = "0171" & Format$(1000000 + i, "0000000"): a("AdmissionDate") = DateSerial(Year(Date) - 1, 7, 1)
        a("NomineeName") = "Demo Nominee": a("NomineeSharePct") = 100: a("AreaID") = areaID
        id = Mem_Save(a)
        ids.Add id
        Set u = NewDict()
        u("UnitType") = "Flat": u("UnitNo") = "A-" & (i + 1): u("BlockRoadMarket") = "Block A"
        u("OwnerMemberID") = id: u("MonthlyCharge") = 1500 + 100 * (i Mod 3): u("IsActive") = 1
        Unit_Save u
        sid = Sav_FindAccount(id, "Compulsory")
        Set lines = New Collection
        lines.Add Rcpt_NewLine("AdmissionFee", Val(Setting_Get("AdmissionFee", "100")), id)
        lines.Add Rcpt_NewLine("Share", 10 * Shr_FaceValue(), id, 10)
        lines.Add Rcpt_NewLine("Savings", 12000, sid)          ' enough for the 25% savings rule of the demo loans
        Set hdr = NewDict()
        hdr("ReceiptDate") = DateSerial(Year(Date) - 1, 7, 5): hdr("MemberID") = id: hdr("PayMode") = "Cash"
        Rcpt_Post hdr, lines
    Next i
    For i = 1 To 4
        lid = Loan_Apply(ids(i), "LP001", 10000 * i, 12, "Demo", Date - 60)
        Loan_AddGuarantor lid, ids(i + 4), "", "", "", "Other", ""
        Loan_AddGuarantor lid, ids(i + 5), "", "", "", "Other", ""
        Loan_Approve lid, 10000 * i, "DEMO-RES-" & i, Date - 55
        Loan_Disburse lid, Date - 50, Date - 20, Acc_For("CASH")
        If i Mod 2 = 1 Then
            Set lines = New Collection
            lines.Add Rcpt_NewLine("Loan", Loan_DueNow(lid, Date - 18), lid)
            Set hdr = NewDict()
            hdr("ReceiptDate") = Date - 18: hdr("MemberID") = ids(i): hdr("PayMode") = "bKash": hdr("TrxRef") = "DEMO" & i
            Rcpt_Post hdr, lines
        End If
    Next i
    Bill_Generate MonthKey(Date), DateSerial(Year(Date), Month(Date), 1)
    ' two staff so the salary screen has something to prepare
    Set a = NewDict()
    a("NameBn") = "Kamrul Hasan": a("NameEn") = "Kamrul Hasan": a("Designation") = "Accountant": a("Mobile") = "01811000001"
    a("JoinDate") = DateSerial(Year(Date) - 1, 7, 1): a("BasicSalary") = 12000: a("Allowance") = 2000: a("IsCollector") = 0: a("Status") = "Active"
    Staff_Save a, ""
    Set a = NewDict()
    a("NameBn") = "Selim Reza": a("NameEn") = "Selim Reza": a("Designation") = "Collector": a("Mobile") = "01811000002"
    a("JoinDate") = DateSerial(Year(Date) - 1, 7, 1): a("BasicSalary") = 8000: a("Allowance") = 1000: a("IsCollector") = 1: a("Status") = "Active"
    colID = Staff_Save(a, "")
    ' v1.8.0: the collector is the field officer of the block, with a monthly target
    Set a = NewDict(): a("CollectorStaffID") = colID
    Data_Update "tblAreas", areaID, a
    For i = 1 To ids.Count
        Mem_TransferOfficer ids(i), colID, DateSerial(Year(Date) - 1, 7, 1), "Demo"
    Next i
    Set a = NewDict()
    a("OfficerID") = colID: a("PeriodType") = "Monthly": a("FromDate") = DateSerial(Year(Date), Month(Date), 1)
    a("ToDate") = DateSerial(Year(Date), Month(Date) + 1, 0): a("TargetAmount") = 50000: a("TargetMembers") = 12
    Data_SaveAudited "tblTargets", "", a
    ' a DPS with deposits and a daily loan at a whole-term rate with compulsory savings per instalment
    did = Sav_Open(ids(7), "DPS", 1000, 12, 8, DateSerial(Year(Date) - 1, 8, 1), "Monthly")
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Savings", 6000, did)
    Set hdr = NewDict(): hdr("ReceiptDate") = Date - 30: hdr("MemberID") = ids(7): hdr("PayMode") = "Cash"
    Rcpt_Post hdr, lines
    Set o = NewDict(): o("SavingsPerInst") = 20
    lid = Loan_Apply(ids(9), "LP901", 5000, 50, "Demo daily", Date - 20, o)
    Loan_AddGuarantor lid, ids(10), "", "", "", "Other", "", 1      ' v1.9.0: guarantor 1 is required
    Set o = NewDict(): o("Name") = "Demo Reference": o("Mobile") = "01911000001": o("Address") = "Demo address"
    Loan_SaveParties lid, Loan_Parties(lid)("G1"), Nothing, o, Nothing
    Loan_Approve lid, 5000, "DEMO-RES-9", Date - 15
    Loan_Disburse lid, Date - 14, Loan_FirstDue(Date - 14, "Daily"), Acc_For("CASH")
    Set lines = New Collection
    lines.Add Rcpt_NewLine("Loan", Loan_DueNow(lid, Date - 1), lid)
    Set hdr = NewDict(): hdr("ReceiptDate") = Date - 1: hdr("MemberID") = ids(9): hdr("PayMode") = "Cash"
    Rcpt_Post hdr, lines
    AppEnd st
    Home_Refresh
    App_DashboardRefresh
    App_DemoSeed = "demo data: " & ids.Count & " members, 5 loans (1 daily with savings), 1 DPS, bills " & MonthKey(Date) & ", 2 staff, officer + target"
    Exit Function
EH:
    AppEnd st
    App_DemoSeed = "demo data stopped: " & Err.Description
End Function
