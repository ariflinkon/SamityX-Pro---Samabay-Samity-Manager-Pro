Attribute VB_Name = "modMigrate"
'===============================================================================
' modMigrate (v1.8.0) - schema 1 -> 2, run by App_Migrate after a restore of an older
' file (core Mig_Upgrade). The restore has already matched the columns by name, added
' the new accounts / account roles / settings / list items (merge by natural key) and
' kept the seeded partners. This step only fills safe defaults in the new columns so
' every existing figure stays the same:
'   savings accounts  Frequency Monthly, InstAmount = MonthlyAmount, ProfitMode Maturity, approved
'   loan products     RateBasis Annual (their schedules do not change), LoanType Cash
'   loans             RateBasis Annual, LoanType Cash, EndDate from the schedule, OfficerID
'   members           MemberType General, OfficerID = collector of the member's area,
'                     the single nominee copied into tblNominees
'   receipts          OfficerID = the member's officer (for officer reports of the past)
' Columns are written in one block per table (fast on 100,000+ rows). Nothing is deleted.
'
' Schema 2 -> 3 (v1.9.0, Mig_V3): guarantors get their number (GuarantorNo 1, 2, ...) in
' the order they were added to each loan; tblLoanReferences starts empty. Addresses are
' free text everywhere: any data-validation list left on an address column of the data
' sheets (e.g. a ward list added by hand) is removed.
'===============================================================================
Option Explicit

Public Sub Mig_V2()
    Dim t0 As Double
    t0 = Timer
    FillIfEmpty "tblSavingsAcc", "Frequency", "Monthly"
    FillFromCol "tblSavingsAcc", "InstAmount", "MonthlyAmount"
    FillIfEmpty "tblSavingsAcc", "ProfitMode", "Maturity"
    FillIfEmpty "tblSavingsAcc", "ApprovalStatus", "Approved"
    FillIfEmpty "tblLoanProducts", "RateBasis", "Annual"
    FillIfEmpty "tblLoanProducts", "LoanType", "Cash"
    FillIfEmpty "tblLoans", "RateBasis", "Annual"
    FillIfEmpty "tblLoans", "LoanType", "Cash"
    FillIfEmpty "tblMembers", "MemberType", "General"
    Data_ClearCache
    MembersOfficer
    LoansEndDateOfficer
    ReceiptsOfficer
    Nominees
    Data_ClearCache
    App_ClearCache
    Audit_Log "MIGRATE", "Schema", "2", "v1.8.0 defaults filled in " & Format$(Timer - t0, "0.0") & " s"
End Sub

' Writes a whole column at once (the data sheet is unprotected for the write).
Private Sub WriteCol(ByVal tbl As String, ByVal col As String, ByRef v As Variant)
    Dim lo As ListObject
    Set lo = Data_Lo(tbl)
    If lo.DataBodyRange Is Nothing Then Exit Sub
    Sheet_Unprotect lo.Parent
    lo.ListColumns(col).DataBodyRange.Value2 = v
    Sheet_ProtectLater lo.Parent
End Sub

Private Function ColValues(ByVal tbl As String, ByVal col As String) As Variant
    Dim lo As ListObject, v As Variant, r() As Variant
    Set lo = Data_Lo(tbl)
    If lo.DataBodyRange Is Nothing Then Exit Function
    v = lo.ListColumns(col).DataBodyRange.Value2
    If Not IsArray(v) Then ReDim r(1 To 1, 1 To 1): r(1, 1) = v: v = r
    ColValues = v
End Function

Private Sub FillIfEmpty(ByVal tbl As String, ByVal col As String, ByVal value As Variant)
    Dim v As Variant, i As Long, ch As Boolean
    If Not Data_HasCol(tbl, col) Then Exit Sub
    v = ColValues(tbl, col)
    If IsEmpty(v) Then Exit Sub
    For i = 1 To UBound(v, 1)
        If LenB(NzStr(v(i, 1))) = 0 Then v(i, 1) = value: ch = True
    Next i
    If ch Then WriteCol tbl, col, v
End Sub

Private Sub FillFromCol(ByVal tbl As String, ByVal col As String, ByVal fromCol As String)
    Dim v As Variant, f As Variant, i As Long, ch As Boolean
    v = ColValues(tbl, col): f = ColValues(tbl, fromCol)
    If IsEmpty(v) Or IsEmpty(f) Then Exit Sub
    For i = 1 To UBound(v, 1)
        If NzNum(v(i, 1)) = 0 And NzNum(f(i, 1)) <> 0 Then v(i, 1) = f(i, 1): ch = True
    Next i
    If ch Then WriteCol tbl, col, v
End Sub

Private Sub MembersOfficer()
    Dim ids As Variant, off As Variant, i As Long, ch As Boolean, o As String
    ids = ColValues("tblMembers", "MemberID"): off = ColValues("tblMembers", "OfficerID")
    If IsEmpty(ids) Then Exit Sub
    For i = 1 To UBound(ids, 1)
        If LenB(NzStr(off(i, 1))) = 0 Then
            o = Mem_Officer(NzStr(ids(i, 1)))
            If LenB(o) > 0 Then off(i, 1) = o: ch = True
        End If
    Next i
    If ch Then WriteCol "tblMembers", "OfficerID", off
End Sub

Private Sub LoansEndDateOfficer()
    Dim ids As Variant, mem As Variant, ed As Variant, off As Variant, i As Long, v As Variant
    ids = ColValues("tblLoans", "LoanID")
    If IsEmpty(ids) Then Exit Sub
    mem = ColValues("tblLoans", "MemberID"): ed = ColValues("tblLoans", "EndDate"): off = ColValues("tblLoans", "OfficerID")
    For i = 1 To UBound(ids, 1)
        If NzNum(ed(i, 1)) = 0 Then
            v = Loan_EndDate(NzStr(ids(i, 1)))
            If Not IsEmpty(v) Then ed(i, 1) = CDbl(CDate(v))
        End If
        If LenB(NzStr(off(i, 1))) = 0 Then off(i, 1) = Mem_Officer(NzStr(mem(i, 1)))
    Next i
    WriteCol "tblLoans", "EndDate", ed
    WriteCol "tblLoans", "OfficerID", off
End Sub

Private Sub ReceiptsOfficer()
    Dim mem As Variant, off As Variant, i As Long, cache As Object, k As String, ch As Boolean
    mem = ColValues("tblReceipts", "MemberID")
    If IsEmpty(mem) Then Exit Sub
    off = ColValues("tblReceipts", "OfficerID")
    Set cache = NewDict()
    For i = 1 To UBound(mem, 1)
        If LenB(NzStr(off(i, 1))) = 0 And LenB(NzStr(mem(i, 1))) > 0 Then
            k = NzStr(mem(i, 1))
            If Not cache.Exists(k) Then cache(k) = Mem_Officer(k)
            If LenB(cache(k)) > 0 Then off(i, 1) = cache(k): ch = True
        End If
    Next i
    If ch Then WriteCol "tblReceipts", "OfficerID", off
End Sub

Private Sub Nominees()
    Dim a As Variant, i As Long, have As Object, recs As New Collection, d As Object, n As Variant
    Set have = NewDict()
    n = Data_GetAll("tblNominees")
    If Not IsEmpty(n) Then
        For i = 1 To UBound(n, 1): have(NzStr(n(i, Data_Col("tblNominees", "MemberID")))) = 1: Next i
    End If
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Exit Sub
    For i = 1 To UBound(a, 1)
        If Not have.Exists(NzStr(a(i, 1))) And LenB(NzStr(a(i, Data_Col("tblMembers", "NomineeName")))) > 0 Then
            Set d = NewDict()
            d("MemberID") = NzStr(a(i, 1))
            d("Name") = a(i, Data_Col("tblMembers", "NomineeName"))
            d("Relation") = a(i, Data_Col("tblMembers", "NomineeRelation"))
            d("NID") = a(i, Data_Col("tblMembers", "NomineeNID"))
            d("SharePct") = IIf(NzNum(a(i, Data_Col("tblMembers", "NomineeSharePct"))) > 0, a(i, Data_Col("tblMembers", "NomineeSharePct")), 100)
            recs.Add d
        End If
    Next i
    If recs.Count > 0 Then Data_AddMany "tblNominees", recs
End Sub

' Schema 4 -> 5 (v2.1.0): two new tables (field collections waiting for approval, their lines) start
' empty, and the new settings (FieldEntryApproval, FieldApprovalAccountant, GDrive*) come in with
' their defaults through the settings merge. Receipts already posted stay as they are: nothing old
' is moved into the pending list. Google Drive starts disconnected (the permission belongs to a PC's
' licence device, not to the file).
Public Sub Mig_V5()
    Dim k As Variant
    For Each k In Array("GDriveEmail", "GDriveFolderId", "GDriveLastBackupAt", "GDriveLastStatus")
        If LenB(Setting_Get(CStr(k))) > 0 Then Setting_Set CStr(k), ""
    Next k
    If Setting_Get("GDriveBackupEnabled", "0") <> "0" Then Setting_Set "GDriveBackupEnabled", "0"
    Data_ClearCache
    App_ClearCache
    Audit_Log "MIGRATE", "Schema", "5", "v2.1.0 field approval and Google Drive backup tables / settings"
End Sub

' Schema 3 -> 4 (v1.12.0): the committee became its own register. Rows that point to a customer
' member get that member's name and mobile, so nothing is lost.
Public Sub Mig_V4()
    Dim a As Variant, i As Long, d As Object, mid_ As String, m As Object
    a = Data_GetAll("tblCommittee")
    If IsEmpty(a) Then Exit Sub
    For i = 1 To UBound(a, 1)
        mid_ = NzStr(a(i, Data_Col("tblCommittee", "MemberID")))
        If LenB(NzStr(a(i, Data_Col("tblCommittee", "Name_bn")))) = 0 And LenB(mid_) > 0 Then
            Set m = Data_GetRecord("tblMembers", mid_)
            If Not m Is Nothing Then
                Set d = NewDict()
                d("Name_bn") = NzStr(m("NameBn")): d("Mobile") = NzStr(m("Mobile")): d("NID") = NzStr(m("NID"))
                Data_Update "tblCommittee", NzStr(a(i, 1)), d
            End If
        End If
    Next i
End Sub

Public Sub Mig_V3()
    Dim t0 As Double
    t0 = Timer
    GuarantorNumbers
    Mig_FreeTextAddresses
    Data_ClearCache
    App_ClearCache
    Audit_Log "MIGRATE", "Schema", "3", "v1.9.0 guarantor numbers filled in " & Format$(Timer - t0, "0.0") & " s"
End Sub

Private Sub GuarantorNumbers()
    Dim ln As Variant, no As Variant, vd As Variant, i As Long, cnt As Object, k As String, ch As Boolean
    If Not Data_HasCol("tblGuarantors", "GuarantorNo") Then Exit Sub
    ln = ColValues("tblGuarantors", "LoanID")
    If IsEmpty(ln) Then Exit Sub
    no = ColValues("tblGuarantors", "GuarantorNo"): vd = ColValues("tblGuarantors", "IsVoid")
    Set cnt = NewDict()
    For i = 1 To UBound(ln, 1)
        If NzNum(vd(i, 1)) = 0 Then
            k = NzStr(ln(i, 1))
            cnt(k) = NzNum(cnt(k)) + 1
            If NzNum(no(i, 1)) = 0 Then no(i, 1) = cnt(k): ch = True
        End If
    Next i
    If ch Then WriteCol "tblGuarantors", "GuarantorNo", no
End Sub

' Address columns take any text: removes a validation list (e.g. ward numbers) from them.
Public Sub Mig_FreeTextAddresses()
    Dim it As Variant, lo As ListObject
    On Error Resume Next
    For Each it In Array(Array("tblMembers", "PresentAddress"), Array("tblMembers", "PermanentAddress"), _
                         Array("tblGuarantors", "Address"), Array("tblLoanReferences", "Address"), Array("tblNominees", "Address"))
        Set lo = Nothing
        Set lo = Data_Lo(CStr(it(0)))
        If Not lo Is Nothing Then
            If Data_HasCol(CStr(it(0)), CStr(it(1))) Then
                Sheet_Unprotect lo.Parent
                lo.ListColumns(CStr(it(1))).Range.Validation.Delete
                Sheet_ProtectLater lo.Parent
            End If
        End If
    Next it
    On Error GoTo 0
End Sub
