Attribute VB_Name = "modMembers"
'===============================================================================
' modMembers - admission, profile, nominee, status. Members are never deleted;
' only Status (Active/Inactive/Resigned/Expelled/Deceased) changes.
' A compulsory savings account is opened automatically on admission.
'===============================================================================
Option Explicit

' 01XXXXXXXXX (Bangladesh mobile). Accepts Bangla digits, spaces, dashes, +88.
Public Function Mem_NormalizeMobile(ByVal s As String) As String
    s = ToAsciiDigits(Trim$(s))
    s = Replace(Replace(Replace(Replace(s, " ", ""), "-", ""), "(", ""), ")", "")
    If Left$(s, 3) = "+88" Then s = Mid$(s, 4)
    If Left$(s, 2) = "88" And Len(s) = 13 Then s = Mid$(s, 3)
    Mem_NormalizeMobile = s
End Function

Public Function Mem_MobileOK(ByVal s As String) As Boolean
    Mem_MobileOK = (s Like "01[3-9]########")
End Function

Public Function Mem_NidOK(ByVal s As String) As Boolean
    s = ToAsciiDigits(Trim$(s))
    If s Like "*[!0-9]*" Then Exit Function
    Mem_NidOK = (Len(s) = 10 Or Len(s) = 13 Or Len(s) = 17)
End Function

' Returns "" when valid, otherwise the message to show.
Public Function Mem_Validate(ByVal rec As Object, ByVal memberID As String) As String
    Dim s As String, a As Variant, i As Long, cN As Long, cI As Long, cV As Long, d As Variant, adm As Variant
    If LenB(Trim$(NzStr(rec("NameBn")))) = 0 Then Mem_Validate = T("mem.err.name"): Exit Function
    If LenB(Trim$(NzStr(rec("FatherOrHusband")))) = 0 Then Mem_Validate = T("mem.err.father"): Exit Function
    s = Mem_NormalizeMobile(NzStr(rec("Mobile")))
    If Not Mem_MobileOK(s) Then Mem_Validate = T("mem.err.mobile"): Exit Function
    rec("Mobile") = s
    s = Mem_NormalizeMobile(NzStr(rec("AltMobile")))
    If LenB(s) > 0 And Not Mem_MobileOK(s) Then Mem_Validate = T("mem.err.mobile"): Exit Function
    rec("AltMobile") = s
    s = ToAsciiDigits(Trim$(NzStr(rec("NID"))))
    If LenB(s) > 0 And Not Mem_NidOK(s) Then Mem_Validate = T("mem.err.nid"): Exit Function
    rec("NID") = s
    s = ToAsciiDigits(Trim$(NzStr(rec("NomineeNID"))))
    If LenB(s) > 0 And Not Mem_NidOK(s) Then Mem_Validate = T("mem.err.nid"): Exit Function
    rec("NomineeNID") = s
    adm = rec("AdmissionDate")
    If Not IsDateValue(adm) Then Mem_Validate = T("mem.err.admdate"): Exit Function
    If CDate(adm) > Date Then Mem_Validate = T("mem.err.admdate"): Exit Function
    d = rec("DOB")
    If IsDateValue(d) Then
        If DateAdd("yyyy", 18, CDate(d)) > CDate(adm) Then Mem_Validate = T("mem.err.age"): Exit Function
    End If
    If NzNum(rec("NomineeSharePct")) < 0 Or NzNum(rec("NomineeSharePct")) > 100 Then Mem_Validate = T("mem.err.nomineepct"): Exit Function
    If LenB(NzStr(rec("NomineeName"))) = 0 Then Mem_Validate = T("mem.err.nominee"): Exit Function
    ' unique NID
    If LenB(NzStr(rec("NID"))) > 0 Then
        a = Data_GetAll("tblMembers")
        If Not IsEmpty(a) Then
            cN = Data_Col("tblMembers", "NID"): cI = Data_Col("tblMembers", "MemberID"): cV = Data_Col("tblMembers", "IsVoid")
            For i = 1 To UBound(a, 1)
                If NzStr(a(i, cN)) = rec("NID") And NzStr(a(i, cI)) <> memberID And NzNum(a(i, cV)) = 0 Then
                    Mem_Validate = TF("mem.err.niddup", NzStr(a(i, Data_Col("tblMembers", "MemberNo"))))
                    Exit Function
                End If
            Next i
        End If
    End If
End Function

' Creates or updates a member. rec keys = tblMembers columns. Returns MemberID.
' A new member is Active, or Pending when the approval step is on (Settings > ApprovalWorkflow);
' the compulsory savings account is opened when the member becomes active.
' A changed OfficerID is a transfer: it is written to tblOfficerHistory.
' areaText (v1.10.0, member form): the area / market / collection route as typed; it sets AreaID
' through Mem_AreaEnsure after the member passed validation ("" = no area). Left out = AreaID as given.
Public Function Mem_Save(ByVal rec As Object, Optional ByVal memberID As String = "", Optional ByVal areaText As Variant) As String
    Dim msg As String, id As String, changed As String, old As Object, newOff As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2200, , T("post.err.licence")
    msg = Mem_Validate(rec, memberID)
    If LenB(msg) > 0 Then Err.Raise vbObjectError + 2201, , msg
    If Not IsMissing(areaText) Then rec("AreaID") = Mem_AreaEnsure(NzStr(areaText))
    If LenB(memberID) = 0 Then
        rec("MemberNo") = Seq_Next("DOC.MemberNo")
        rec("Status") = IIf(Setting_Get("ApprovalWorkflow", "0") = "1", "Pending", "Active")
        rec("StatusDate") = rec("AdmissionDate")
        If LenB(NzStr(rec("NomineeSharePct"))) = 0 Then rec("NomineeSharePct") = 100
        If LenB(NzStr(rec("MemberType"))) = 0 Then rec("MemberType") = "General"
        If rec("Status") = "Active" Then rec("ApprovedBy") = Sec_UserName()
        If LenB(NzStr(rec("OfficerID"))) = 0 And LenB(NzStr(rec("AreaID"))) > 0 Then rec("OfficerID") = AreaOfficer(NzStr(rec("AreaID")))
        id = Data_Add("tblMembers", rec)
        Audit_Log "CREATE", "Member", id, NzStr(rec("MemberNo")) & " " & NzStr(rec("NameBn"))
        If rec("Status") = "Active" Then Sav_Open id, "Compulsory", Val(Setting_Get("MinMonthlySavings", "0")), 0, 0, CDate(rec("AdmissionDate"))
        If LenB(NzStr(rec("OfficerID"))) > 0 Then LogOfficer id, "", NzStr(rec("OfficerID")), CDate(rec("AdmissionDate")), T("mem.newmember")
    Else
        id = memberID
        Set old = Data_GetRecord("tblMembers", id)
        If rec.Exists("Status") Then rec.Remove "Status"            ' status changes go through Mem_SetStatus
        If rec.Exists("MemberNo") Then rec.Remove "MemberNo"
        If rec.Exists("OfficerID") And Not old Is Nothing Then          ' an officer change is a transfer
            newOff = NzStr(rec("OfficerID"))
            If newOff <> NzStr(old("OfficerID")) And LenB(newOff) > 0 Then
                rec.Remove "OfficerID"
                Mem_TransferOfficer id, newOff, Date, ""
            End If
        End If
        changed = Data_Update("tblMembers", id, rec)
        If LenB(changed) > 0 Then Audit_Log "EDIT", "Member", id, changed
    End If
    Mem_Save = id
End Function

'--- Approval (Pending -> Active) ---------------------------------------------------------
Public Sub Mem_Approve(ByVal memberID As String)
    Dim m As Object, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2200, , T("post.err.licence")
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Err.Raise vbObjectError + 2202, , T("mem.err.notfound")
    If NzStr(m("Status")) <> "Pending" Then Err.Raise vbObjectError + 2205, , T("appr.err.notpending")
    Mem_SetStatus memberID, "Active", Date, T("appr.approved")
    Set d = NewDict(): d("ApprovedBy") = Sec_UserName()
    Data_Update "tblMembers", memberID, d
    If LenB(Sav_FindAccount(memberID, "Compulsory")) = 0 Then
        Sav_Open memberID, "Compulsory", Val(Setting_Get("MinMonthlySavings", "0")), 0, 0, Date
    End If
End Sub

Public Sub Mem_Reject(ByVal memberID As String, ByVal note As String)
    Dim m As Object
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Err.Raise vbObjectError + 2202, , T("mem.err.notfound")
    If NzStr(m("Status")) <> "Pending" Then Err.Raise vbObjectError + 2205, , T("appr.err.notpending")
    Mem_SetStatus memberID, "Inactive", Date, T("appr.rejected") & " " & note
End Sub

'--- Field officer ------------------------------------------------------------------------
' The member's field officer: tblMembers.OfficerID, else the collector of the member's area.
Public Function Mem_Officer(ByVal memberID As String) As String
    Dim m As Object
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Function
    Mem_Officer = NzStr(m("OfficerID"))
    If LenB(Mem_Officer) = 0 Then Mem_Officer = AreaOfficer(NzStr(m("AreaID")))
End Function

'--- Area / market / collection route (v1.10.0) ----------------------------------------------
' The member form takes any area, market or collection-route name as typed (no fixed list). The
' name is kept in tblAreas so the collector, collection day, area reports and the collection sheet
' keep working: the same name (case and extra spaces ignored) reuses its area row, a new name adds
' one. Existing members keep their AreaID; nothing is renamed or deleted.
Private Function AreaKey(ByVal s As String) As String
    s = Trim$(Replace(Replace(s, vbCr, " "), vbLf, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    AreaKey = LCase$(s)
End Function

' AreaID of an area name ("" when none). An active area wins over an inactive one of the same name.
Public Function Mem_AreaFind(ByVal areaName As String) As String
    Dim a As Variant, i As Long, cN As Long, cA As Long, key As String, inactive As String
    key = AreaKey(areaName)
    If LenB(key) = 0 Then Exit Function
    a = Data_GetAll("tblAreas")
    If IsEmpty(a) Then Exit Function
    cN = Data_Col("tblAreas", "AreaName"): cA = Data_Col("tblAreas", "IsActive")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblAreas", "IsVoid"))) = 0 Then
            If AreaKey(NzStr(a(i, cN))) = key Then
                If NzNum(a(i, cA)) <> 0 Then Mem_AreaFind = NzStr(a(i, 1)): Exit Function
                If LenB(inactive) = 0 Then inactive = NzStr(a(i, 1))
            End If
        End If
    Next i
    Mem_AreaFind = inactive
End Function

' AreaID for a typed name: the existing area (switched back on if it was inactive) or a new one.
Public Function Mem_AreaEnsure(ByVal areaName As String) As String
    Dim id As String, d As Object, r As Object, nm As String
    nm = Trim$(Replace(Replace(areaName, vbCr, " "), vbLf, " "))
    Do While InStr(nm, "  ") > 0
        nm = Replace(nm, "  ", " ")
    Loop
    If LenB(nm) = 0 Then Exit Function
    id = Mem_AreaFind(nm)
    If LenB(id) > 0 Then
        Set r = Data_GetRecord("tblAreas", id)
        If Not r Is Nothing Then
            If NzNum(r("IsActive")) = 0 Then
                Set d = NewDict(): d("IsActive") = 1
                Data_Update "tblAreas", id, d
                Audit_Log "EDIT", "Area", id, "active again: " & nm
            End If
        End If
    Else
        Set d = NewDict()
        d("AreaName") = nm: d("IsActive") = 1
        id = Data_Add("tblAreas", d)
        Audit_Log "CREATE", "Area", id, nm
    End If
    Mem_AreaEnsure = id
End Function

' Name of an area (also an inactive one), "" when none.
Public Function Mem_AreaName(ByVal areaID As String) As String
    Dim r As Object
    If LenB(areaID) = 0 Then Exit Function
    Set r = Data_GetRecord("tblAreas", areaID)
    If Not r Is Nothing Then Mem_AreaName = NzStr(r("AreaName"))
End Function

Private Function AreaOfficer(ByVal areaID As String) As String
    Dim ar As Object
    If LenB(areaID) = 0 Then Exit Function
    Set ar = Data_GetRecord("tblAreas", areaID)
    If Not ar Is Nothing Then AreaOfficer = NzStr(ar("CollectorStaffID"))
End Function

Private Sub LogOfficer(ByVal memberID As String, ByVal fromOff As String, ByVal toOff As String, ByVal d As Date, ByVal note As String)
    Dim h As Object
    Set h = NewDict()
    h("MemberID") = memberID: h("FromOfficerID") = fromOff: h("ToOfficerID") = toOff: h("ChangeDate") = d: h("Note") = note
    Data_Add "tblOfficerHistory", h
End Sub

' Moves one member to another officer; the member's active loans follow. History is kept.
Public Sub Mem_TransferOfficer(ByVal memberID As String, ByVal toOfficer As String, ByVal onDate As Date, ByVal note As String)
    Dim m As Object, d As Object, a As Variant, i As Long, fromOff As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2200, , T("post.err.licence")
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Err.Raise vbObjectError + 2202, , T("mem.err.notfound")
    If Data_GetRecord("tblStaff", toOfficer) Is Nothing Then Err.Raise vbObjectError + 2206, , T("fld.err.officer")
    fromOff = Mem_Officer(memberID)
    If fromOff = toOfficer Then Exit Sub
    Set d = NewDict(): d("OfficerID") = toOfficer
    Data_Update "tblMembers", memberID, d
    a = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Select Case NzStr(a(i, Data_Col("tblLoans", "Status")))
                Case "Applied", "Approved", "Active": Data_Update "tblLoans", NzStr(a(i, 1)), d
            End Select
        Next i
    End If
    LogOfficer memberID, fromOff, toOfficer, onDate, note
    Audit_Log "EDIT", "Member", memberID, "officer " & fromOff & " -> " & toOfficer
End Sub

' Moves every active member of one officer (optionally one area) to another officer. Returns the count.
Public Function Mem_TransferAll(ByVal fromOfficer As String, ByVal toOfficer As String, ByVal onDate As Date, _
                                ByVal note As String, Optional ByVal areaID As String = "") As Long
    Dim a As Variant, i As Long, id As String
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        id = NzStr(a(i, 1))
        If NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 Then
            If (LenB(areaID) = 0 Or NzStr(a(i, Data_Col("tblMembers", "AreaID"))) = areaID) Then
                If Mem_Officer(id) = fromOfficer And NzStr(a(i, Data_Col("tblMembers", "Status"))) = "Active" Then
                    Mem_TransferOfficer id, toOfficer, onDate, note
                    Mem_TransferAll = Mem_TransferAll + 1
                End If
            End If
        End If
    Next i
End Function

' Age in whole years on a date ("" when no date of birth).
Public Function Mem_Age(ByVal memberID As String, Optional ByVal onDate As Variant) As Variant
    Dim m As Object, dob As Date, y As Long
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Function
    If Not IsDateValue(m("DOB")) Then Exit Function
    If IsMissing(onDate) Then onDate = Date
    dob = CDate(m("DOB"))
    y = Year(onDate) - Year(dob)
    If DateSerial(Year(onDate), Month(dob), Day(dob)) > CDate(onDate) Then y = y - 1
    Mem_Age = y
End Function

' Nominee shares of a member (tblNominees) must not pass 100%. Returns "" or the message.
Public Function Mem_NomineeCheck(ByVal memberID As String, ByVal exceptID As String, ByVal addPct As Double) As String
    Dim a As Variant, i As Long, tt As Double
    a = Data_Select("tblNominees", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, 1)) <> exceptID Then tt = tt + NzNum(a(i, Data_Col("tblNominees", "SharePct")))
        Next i
    End If
    If tt + addPct > 100.001 Then Mem_NomineeCheck = TF("mem.err.nomineetotal", FmtNum(tt + addPct))
End Function

Public Sub Mem_SetStatus(ByVal memberID As String, ByVal status As String, ByVal statusDate As Date, ByVal note As String)
    Dim d As Object, old As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2200, , T("post.err.licence")
    Set old = Data_GetRecord("tblMembers", memberID)
    If old Is Nothing Then Err.Raise vbObjectError + 2202, , T("mem.err.notfound")
    Set d = NewDict()
    d("Status") = status: d("StatusDate") = statusDate: d("StatusNote") = note
    Data_Update "tblMembers", memberID, d
    Audit_Log "EDIT", "Member", memberID, "Status " & NzStr(old("Status")) & " -> " & status & " " & note
End Sub

Public Function Mem_Get(ByVal memberID As String) As Object
    Set Mem_Get = Data_GetRecord("tblMembers", memberID)
End Function

Public Function Mem_Name(ByVal memberID As String) As String
    Dim r As Object
    Set r = Data_GetRecord("tblMembers", memberID)
    If r Is Nothing Then Exit Function
    If Lang_Current() = "en" And LenB(NzStr(r("NameEn"))) > 0 Then Mem_Name = NzStr(r("NameEn")) Else Mem_Name = NzStr(r("NameBn"))
End Function

Public Function Mem_IsActive(ByVal memberID As String) As Boolean
    Dim r As Object
    Set r = Data_GetRecord("tblMembers", memberID)
    If r Is Nothing Then Exit Function
    Mem_IsActive = (NzStr(r("Status")) = "Active") And NzNum(r("IsVoid")) = 0
End Function

' Accepts a member number, member ID or mobile; returns MemberID or "".
Public Function Mem_Resolve(ByVal key As String) As String
    Dim r As Long
    key = Trim$(ToAsciiDigits(key))
    If LenB(key) = 0 Then Exit Function
    r = Data_FindRow("tblMembers", "MemberNo", key)
    If r = 0 And Len(key) < 8 And Not key Like "*[!0-9]*" Then      ' "7" finds member no. 0007
        Dim w As Long
        For w = Len(key) + 1 To 8
            r = Data_FindRow("tblMembers", "MemberNo", String$(w - Len(key), "0") & key)
            If r > 0 Then Exit For
        Next w
    End If
    If r = 0 Then r = Data_FindRow("tblMembers", "MemberID", UCase$(key))
    If r = 0 Then r = Data_FindRow("tblMembers", "Mobile", Mem_NormalizeMobile(key))
    If r = 0 Then                                       ' v1.12.0: a name (or part of it) that fits one member
        Dim hits As Variant
        hits = Mem_Search(key, True)
        If Not IsEmpty(hits) Then
            If UBound(hits, 1) = 0 Then Mem_Resolve = NzStr(hits(0, 0))
        End If
        Exit Function
    End If
    Mem_Resolve = NzStr(Data_Lo("tblMembers").DataBodyRange.Cells(r, 1).Value2)
End Function

' Search by number, name (bn/en, contains), mobile or NID. Returns 0-based 2D array:
' MemberID, MemberNo, Name, Mobile, Status label (max 300 rows), or Empty.
Public Function Mem_Search(ByVal text As String, Optional ByVal activeOnly As Boolean = False) As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant, tx As String, hit As Boolean
    Dim cI As Long, cNo As Long, cB As Long, cE As Long, cM As Long, cN As Long, cS As Long, cV As Long
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Exit Function
    tx = LCase$(Trim$(ToAsciiDigits(text)))
    cI = Data_Col("tblMembers", "MemberID"): cNo = Data_Col("tblMembers", "MemberNo")
    cB = Data_Col("tblMembers", "NameBn"): cE = Data_Col("tblMembers", "NameEn")
    cM = Data_Col("tblMembers", "Mobile"): cN = Data_Col("tblMembers", "NID")
    cS = Data_Col("tblMembers", "Status"): cV = Data_Col("tblMembers", "IsVoid")
    ReDim r(0 To 299, 0 To 4)
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And (Not activeOnly Or NzStr(a(i, cS)) = "Active") Then
            If LenB(tx) = 0 Then
                hit = True
            Else
                hit = (LCase$(NzStr(a(i, cNo))) = tx) Or (InStr(1, LCase$(NzStr(a(i, cB))), tx) > 0) _
                    Or (InStr(1, LCase$(NzStr(a(i, cE))), tx) > 0) Or (InStr(1, NzStr(a(i, cM)), tx) > 0) _
                    Or (NzStr(a(i, cN)) = tx)
            End If
            If hit Then
                r(n, 0) = NzStr(a(i, cI)): r(n, 1) = NzStr(a(i, cNo))
                r(n, 2) = IIf(Lang_Current() = "en" And LenB(NzStr(a(i, cE))) > 0, NzStr(a(i, cE)), NzStr(a(i, cB)))
                r(n, 3) = NzStr(a(i, cM)): r(n, 4) = ListLabel("MemberStatus", NzStr(a(i, cS)))
                n = n + 1
                If n > 299 Then Exit For
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant, j As Long
    ReDim o(0 To n - 1, 0 To 4)
    For i = 0 To n - 1
        For j = 0 To 4: o(i, j) = r(i, j): Next j
    Next i
    Mem_Search = o
End Function

Public Function Mem_Count(Optional ByVal status As String = "Active") As Long
    Dim a As Variant, i As Long, cS As Long, cV As Long
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Exit Function
    cS = Data_Col("tblMembers", "Status"): cV = Data_Col("tblMembers", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And (LenB(status) = 0 Or NzStr(a(i, cS)) = status) Then Mem_Count = Mem_Count + 1
    Next i
End Function

' Admission fee already received (non-void receipt line AdmissionFee with RefID = member)?
Public Function Mem_AdmissionPaid(ByVal memberID As String) As Boolean
    Dim a As Variant, i As Long, cT As Long, cR As Long, cV As Long
    a = Data_GetAll("tblReceiptLines")
    If IsEmpty(a) Then Exit Function
    cT = Data_Col("tblReceiptLines", "LineType"): cR = Data_Col("tblReceiptLines", "RefID")
    cV = Data_Col("tblReceiptLines", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cR)) = memberID Then
            If NzStr(a(i, cT)) = "AdmissionFee" And NzNum(a(i, cV)) = 0 Then Mem_AdmissionPaid = True: Exit Function
        End If
    Next i
End Function

'--- Exit settlement (resign / expel / death) -----------------------------------
' Loan payoff = penalties due + all remaining service charge + outstanding principal.
Public Function Mem_LoanPayoff(ByVal loanID As String, ByVal onDate As Date) As Double
    Mem_LoanPayoff = Loan_PayoffAmount(loanID, onDate)
End Function

' Dictionary: Shares, Savings, Dividend, Loans, Bills, Net (positive = payable to member/nominee)
Public Function Mem_SettlementPreview(ByVal memberID As String, ByVal onDate As Date) As Object
    Dim d As Object, a As Variant, i As Long, loans As Double
    Set d = NewDict()
    d("Shares") = Shr_Amount(memberID)
    d("Savings") = Sav_MemberTotal(memberID)
    d("Dividend") = YE_UnpaidDividend(memberID)
    a = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then loans = loans + Mem_LoanPayoff(NzStr(a(i, 1)), onDate)
        Next i
    End If
    d("Loans") = RoundHalfUp(loans, 2)
    d("Bills") = Bill_MemberDuesWithFee(memberID, onDate)
    d("Net") = RoundHalfUp(d("Shares") + d("Savings") + d("Dividend") - d("Loans") - d("Bills"), 2)
    Set Mem_SettlementPreview = d
End Function

' Settles a leaving member: status change, savings withdrawn, shares refunded, dividends paid,
' loan and bill dues collected from the proceeds. All through normal vouchers. Returns net paid.
Public Function Mem_Settle(ByVal memberID As String, ByVal newStatus As String, ByVal onDate As Date, _
                           ByVal cashAccount As String, ByVal note As String) As Double
    Dim sp As Object, a As Variant, i As Long, sid As String, bal As Double, q As Long, hdr As Object, lines As Collection
    Dim payee As String, m As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2200, , T("post.err.licence")
    Select Case newStatus
        Case "Resigned", "Expelled", "Deceased"
        Case Else: Err.Raise vbObjectError + 2203, , T("mem.err.exitstatus")
    End Select
    If Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    Set sp = Mem_SettlementPreview(memberID, onDate)
    If sp("Net") < 0 Then Err.Raise vbObjectError + 2204, , TF("mem.err.owes", FmtMoney(-sp("Net")))
    Set m = Mem_Get(memberID)
    payee = NzStr(m("NameBn"))
    If newStatus = "Deceased" Then payee = TF("mem.nomineeof", NzStr(m("NomineeName")), NzStr(m("NameBn")))
    Mem_SetStatus memberID, newStatus, onDate, note
    ' savings out (lien released first)
    a = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            sid = NzStr(a(i, 1))
            If NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Active" Or NzStr(a(i, Data_Col("tblSavingsAcc", "Status"))) = "Matured" Then
                If NzNum(a(i, Data_Col("tblSavingsAcc", "LienAmount"))) > 0 Then Sav_SetLien sid, 0, ""
                bal = Sav_Balance(sid)
                If bal > 0 Then Sav_Withdraw sid, bal, onDate, cashAccount, TF("mem.narr.exit", payee), True
                Sav_Close sid, onDate
            End If
        Next i
    End If
    q = Shr_Qty(memberID)
    If q > 0 Then Shr_Refund memberID, q, onDate, cashAccount, TF("mem.narr.exit", payee)
    If sp("Dividend") > 0 Then YE_PayMemberDividends memberID, onDate, cashAccount
    ' dues collected from the proceeds
    If sp("Loans") + sp("Bills") > 0 Then
        Set lines = New Collection
        a = Data_Select("tblLoans", "MemberID", memberID)
        If Not IsEmpty(a) Then
            For i = 1 To UBound(a, 1)
                If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then
                    lines.Add Rcpt_NewLine("Loan", Mem_LoanPayoff(NzStr(a(i, 1)), onDate), NzStr(a(i, 1)))
                End If
            Next i
        End If
        a = Data_Select("tblBills", "MemberID", memberID)
        If Not IsEmpty(a) Then
            For i = 1 To UBound(a, 1)
                bal = NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount")))
                If bal > 0.001 Then lines.Add Rcpt_NewLine("Bill", Bill_DueWithFee(NzStr(a(i, 1)), onDate), NzStr(a(i, 1)))
            Next i
        End If
        Set hdr = NewDict()
        hdr("ReceiptDate") = onDate: hdr("MemberID") = memberID: hdr("PayMode") = "Cash"
        hdr("CashBankAccount") = cashAccount: hdr("TrxRef") = "EXIT": hdr("Note") = TF("mem.narr.exit", payee)
        If lines.Count > 0 Then Rcpt_Post hdr, lines
    End If
    Audit_Log "EDIT", "Member", memberID, "settled " & newStatus & " net " & sp("Net")
    Mem_Settle = sp("Net")
End Function
