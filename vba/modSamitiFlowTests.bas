Attribute VB_Name = "modSamitiFlowTests"
'===============================================================================
' modSamitiFlowTests (DEV builds only): the daily work of one society type, step by step, as the
' screens do it (field worker, member, savings, loan apply / approve / disburse, collection with
' receipt, withdrawal, partner capital, books, reports). Each step's error is written to the
' result; nothing is shown on screen. Run UiCheck_Workflow "MFI" (or COLONY / TRADER).
'===============================================================================
Option Explicit

Private mWf As String

'--- Workflow check (dev only): the daily work of one society type, step by step, as the screens do
' it. Errors are caught per step and written to the result (no message box, nothing waits).
Private Sub WfStep(ByVal what As String, ByVal result As String)
    If Err.Number <> 0 Then
        mWf = mWf & "FAIL " & what & ": " & Err.Description & vbLf
        Err.Clear
    Else
        mWf = mWf & "OK   " & what & IIf(LenB(result) > 0, " -> " & result, "") & vbLf
    End If
End Sub

Public Function UiCheck_Workflow(ByVal sType As String) As String
    Dim d As Object, staffID As String, mem As String, sid As String, rid As String, lid As String, lines As Collection
    Dim hdr As Object, r As String, agg As Object, pl As Variant, p0 As Double, bal As Double, dd As Date, rno As String
    mWf = "": gUIAuto = vbYes: gUIErrors = ""
    On Error Resume Next
    Setting_Set "SocietyType", sType
    WfStep "society type " & sType, "partners " & Partner_IsEnabled()
    Set d = NewDict(): d("NameBn") = "Field Worker": d("Designation") = "Collector": d("Mobile") = "01712345670"
    d("BasicSalary") = 15000: d("IsCollector") = True
    staffID = App_RecordSave("tblStaff", "", d)
    WfStep "field worker added", staffID
    Set d = NewDict(): d("NameBn") = "Flow Member": d("FatherOrHusband") = "Father": d("Mobile") = "01712345671"
    d("AdmissionDate") = Date - 400: d("NomineeName") = "Nominee": d("NomineeSharePct") = 100: d("DOB") = DateSerial(1990, 1, 1)
    mem = Mem_Save(d)
    WfStep "new member", mem & " status " & NzStr(Mem_Get(mem)("Status"))
    Mem_TransferOfficer mem, staffID, Date, "flow"
    WfStep "member given to the field worker", Mem_Officer(mem)
    sid = Sav_FindAccount(mem, "Compulsory")
    If LenB(sid) = 0 Then sid = Sav_Open(mem, "Compulsory", 200, 0, 0, Date)
    WfStep "savings account", sid
    Set lines = New Collection: lines.Add Rcpt_NewLine("Savings", 5000, sid)
    Set hdr = NewDict(): hdr("ReceiptDate") = Date: hdr("MemberID") = mem: hdr("PayMode") = "Cash"
    rid = Rcpt_Post(hdr, lines)
    WfStep "savings deposit 5,000 with receipt", rid & ", balance " & Sav_Balance(sid)
    Set d = NewDict(): d("RateBasis") = "Term": d("Frequency") = "Monthly": d("SavingsPerInst") = 0
    lid = Loan_Apply(mem, "LP001", 10000, 10, "Flow", Date, d)
    WfStep "loan application 10,000", lid & " status " & NzStr(Data_GetRecord("tblLoans", lid)("Status"))
    If LenB(lid) = 0 Then
        lid = Loan_Apply(mem, "LP001", 1000, 10, "Flow", Date, d)
        WfStep "loan application 1,000 (within the savings rule)", lid
    End If
    Loan_AddGuarantor lid, "", "Flow Guarantor", "", "01811000019", "Other", "Address", 1
    WfStep "guarantor", ""
    Loan_Approve lid, NzNum(Data_GetRecord("tblLoans", lid)("AppliedAmount")), "RES-FLOW", Date
    WfStep "loan approval", NzStr(Data_GetRecord("tblLoans", lid)("Status"))
    Loan_Disburse lid, Date, Date + 30, Acc_For("CASH")
    WfStep "loan disbursement", "status " & NzStr(Data_GetRecord("tblLoans", lid)("Status")) & ", outstanding " & _
        Loan_OutstandingPrincipal(lid) & ", instalment " & NzNum(Data_GetRecord("tblLoans", lid)("InstallmentAmount")) & _
        ", due on " & FmtDate(dd) & ": " & Loan_DueNow(lid, Date + 30)
    dd = Date + 30
    Set lines = Rcpt_SuggestDues(mem, dd)
    r = ""
    For Each hdr In lines
        r = r & hdr("LineType") & " " & hdr("Amount") & "; "
    Next hdr
    WfStep "dues suggested for " & FmtDate(dd), r
    ' today's collection at the counter: one instalment (as the collection screen posts it)
    Set lines = New Collection: lines.Add Rcpt_NewLine("Loan", NzNum(Data_GetRecord("tblLoans", lid)("InstallmentAmount")), lid)
    Set hdr = NewDict(): hdr("ReceiptDate") = Date: hdr("MemberID") = mem: hdr("PayMode") = "Cash"
    rid = Rcpt_Post(hdr, lines)
    rno = NzStr(Data_GetRecord("tblReceipts", rid)("ReceiptNo"))
    WfStep "instalment collection + receipt", rno & ", loan outstanding " & Loan_OutstandingPrincipal(lid)
    pl = Coll_SheetRows(NzStr(Mem_Get(mem)("AreaID")), dd, staffID)
    WfStep "field worker's collection sheet", IIf(IsEmpty(pl), "0", CStr(UBound(pl, 1))) & " row(s)"
    bal = Sav_Balance(sid)
    r = Sav_Withdraw(sid, 300, Date, Acc_For("CASH"), "flow")
    If Err.Number = 0 Then
        Data_ClearCache
        pl = Data_Select("tblSavingsTxn", "SavAccID", sid)
        r = "voucher " & r & ", balance " & bal & " -> " & Sav_Balance(sid) & ", savings rows " & _
            IIf(IsEmpty(pl), 0, UBound(pl, 1))
    End If
    WfStep "savings withdrawal 300 (compulsory account; only the Admin may)", r
    If Partner_IsEnabled() Then
        pl = Partner_List()
        p0 = Partner_TotalCapital(Date)
        Set d = NewDict(): d("TxnDate") = Date: d("PartnerID") = pl(0, 0): d("TxnType") = "Invest": d("Amount") = 10000
        d("CashAccount") = Acc_For("CASH")
        Partner_Post d
        WfStep "partner investment 10,000", "partner " & pl(0, 0) & ", capital +" & (Partner_TotalCapital(Date) - p0)
    End If
    Set agg = Dash_Agg(dd)
    WfStep "books: trial balance and cash/bank", "Dr " & agg("tbDr") & " Cr " & agg("tbCr") & " reconcile " & Dash_ReconOK(agg)
    Set d = NewDict(): d("D1") = Date: d("D2") = Date + 60
    App_RunReport "DUELIST", d
    WfStep "overdue list report", ActiveSheet.Name
    Set d = NewDict(): d("TEXT") = rno
    App_RunReport "RECEIPT", d
    WfStep "receipt print", ActiveSheet.Name
    Dash_Refresh
    WfStep "home dashboard", gUIErrors
    gUIAuto = 0
    UiCheck_Workflow = mWf
End Function

' Loan application screen: the savings rule switch and the numbers shown in the calculation.
Public Function UiCheck_LoanCalc() As String
    Dim d As Object, mem As String, s As Variant, k As Long, tot As Double, lid As String
    mWf = "": gUIAuto = vbYes
    On Error Resume Next
    Set d = NewDict(): d("NameBn") = "Loan Calc": d("FatherOrHusband") = "Father": d("Mobile") = "01712345690"
    d("AdmissionDate") = Date - 400: d("NomineeName") = "Nominee": d("NomineeSharePct") = 100: d("DOB") = DateSerial(1990, 1, 1)
    mem = Mem_Save(d)
    WfStep "member without savings", mem & ", savings " & Sav_MemberTotal(mem)
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0"
    Setting_Set "SavingsLoanRatioPct", "25"
    WfStep "rule 25% in Settings, loan type 25%", "[" & Loan_Eligibility(mem, "LP001", 10000, 5) & "]"
    Setting_Set "SavingsLoanRatioPct", "0"
    WfStep "rule 0 in Settings", "[" & Loan_Eligibility(mem, "LP001", 10000, 5) & "] (empty = eligible)"
    s = Loan_BuildSchedule(10000, 12, 5, "Flat", "Monthly", Date + 30, "Annual", "", 3000)
    For k = 1 To UBound(s, 1): tot = tot + s(k, 3) + s(k, 4): Next k
    WfStep "10,000 / 5 instalments at 12% a year", "principal " & s(1, 3) & " + charge " & s(1, 4) & " = " & (s(1, 3) + s(1, 4)) & _
        ", total charge " & (tot - 10000) & ", total repay " & tot & ", savings " & s(1, 5) & ", pay each time " & (s(1, 3) + s(1, 4) + s(1, 5))
    Set d = NewDict(): d("RateBasis") = "Annual": d("Frequency") = "Monthly": d("SavingsPerInst") = 3000
    lid = Loan_Apply(mem, "LP001", 10000, 5, "Flow", Date, d)
    WfStep "application saved", lid
    Loan_AddGuarantor lid, "", "Guarantor", "", "01811000029", "Other", "Address", 1
    Loan_Approve lid, 10000, "RES-CALC", Date
    WfStep "approved", NzStr(Data_GetRecord("tblLoans", lid)("Status"))
    Loan_Disburse lid, Date, Date + 30, Acc_For("CASH")
    WfStep "disbursed", "instalment " & NzNum(Data_GetRecord("tblLoans", lid)("InstallmentAmount")) & ", outstanding " & Loan_OutstandingPrincipal(lid)
    gUIAuto = 0
    UiCheck_LoanCalc = mWf
End Function

' Committee / meetings / decisions: the Settings switch, picking members by name, loan approval.
Public Function UiCheck_Committee() As String
    Dim d As Object, mem As String, lid As String, cid As String, mid_ As String, v As Variant
    mWf = "": gUIAuto = vbYes
    On Error Resume Next
    Setting_Set "OneOpenLoanOnly", "0": Setting_Set "MinMembershipMonths", "0": Setting_Set "SavingsLoanRatioPct", "0"
    Set d = NewDict(): d("NameBn") = "Committee Member": d("FatherOrHusband") = "Father": d("Mobile") = "01712345691"
    d("AdmissionDate") = Date - 400: d("NomineeName") = "Nominee": d("NomineeSharePct") = 100: d("DOB") = DateSerial(1990, 1, 1)
    mem = Mem_Save(d)
    WfStep "member found by name", "[" & Mem_Resolve("Committee Member") & "] = " & mem
    WfStep "member found by mobile", "[" & Mem_Resolve("01712345691") & "]"
    WfStep "member pick list", CStr(UBound(App_RefList("member"), 1) + 1) & " members"
    Setting_Set "CommitteeEnabled", "0"
    WfStep "switch off: committee menus hidden", "meetings tile visible " & App_TileVisible("btnMeetings")
    Set d = NewDict(): d("RateBasis") = "Annual": d("Frequency") = "Monthly"
    lid = Loan_Apply(mem, "LP001", 5000, 5, "Flow", Date, d)
    Loan_AddGuarantor lid, "", "Guarantor", "", "01811000039", "Other", "Address", 1
    Loan_Approve lid, 5000, "", Date
    WfStep "switch off: loan approved without a decision number", NzStr(Data_GetRecord("tblLoans", lid)("Status"))
    Setting_Set "CommitteeEnabled", "1"
    WfStep "switch on: committee menus shown", "meetings tile visible " & App_TileVisible("btnMeetings")
    Set d = NewDict(): d("Name_bn") = "Rahim Uddin": d("Post") = "President": d("Mobile") = "01911000001"
    d("TermStart") = Date: d("IsActive") = 1
    cid = App_RecordSave("tblCommittee", "", d)
    WfStep "committee person added to its own register (President)", cid & " " & Cmt_Name(cid)
    WfStep "committee pick list (not customer members)", CStr(UBound(App_RefList("committee"), 1) + 1) & " person(s): " & App_RefList("committee")(0, 1)
    Set d = NewDict(): d("MemberID") = mem: d("Post") = "Member": d("TermStart") = Date: d("IsActive") = 1
    Data_Add "tblCommittee", d
    Mig_V4
    WfStep "old committee row (customer member) moved over by the upgrade", Cmt_Name(NzStr(Data_RecordAt("tblCommittee", Data_Count("tblCommittee"))("CommitteeID")))
    Set d = NewDict(): d("MeetingType") = NzStr(Data_Select("tblLists", "ListName", "MeetingType")(1, Data_Col("tblLists", "Code")))
    d("MeetingNo") = "M-1": d("MeetingDate") = Date: d("ChairMemberID") = cid: d("Agenda") = "Loans"
    d("AttendeesNote") = "0013 Linkon, 0014 Karim"
    mid_ = App_RecordSave("tblMeetings", "", d)
    WfStep "meeting recorded", mid_ & ", chair " & App_RecordDisplay("tblMeetings", "ChairMemberID", cid) & ", attended: " & _
        NzStr(Data_GetRecord("tblMeetings", mid_)("AttendeesNote"))
    Set d = NewDict(): d("ResolutionNo") = "R-2026-01": d("MeetingID") = mid_: d("ResDate") = Date: d("Subject") = "Loan approval"
    WfStep "decision recorded", App_RecordSave("tblResolutions", "", d)
    v = Res_List()
    WfStep "decision pick list", CStr(UBound(v, 1) + 1) & " decision(s), first " & v(0, 0)
    Set d = NewDict(): d("RateBasis") = "Annual": d("Frequency") = "Monthly"
    lid = Loan_Apply(mem, "LP001", 5000, 5, "Flow", Date, d)
    Loan_AddGuarantor lid, "", "Guarantor", "", "01811000049", "Other", "Address", 1
    Loan_Approve lid, 5000, "", Date
    WfStep "switch on: approval without a number is refused (expected FAIL text next)", ""
    Err.Clear
    Loan_Approve lid, 5000, "", Date
    If Err.Number <> 0 Then mWf = mWf & "     -> refused: " & Err.Description & vbLf: Err.Clear
    Loan_Approve lid, 5000, "R-2026-01", Date
    WfStep "switch on: approved with decision R-2026-01", NzStr(Data_GetRecord("tblLoans", lid)("Status"))
    Setting_Set "CommitteeEnabled", "0"
    gUIAuto = 0
    UiCheck_Committee = mWf
End Function
