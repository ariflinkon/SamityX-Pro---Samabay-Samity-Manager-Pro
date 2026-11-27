Attribute VB_Name = "modField"
'===============================================================================
' modField (v1.8.0) - field officers (collection officers).
'   * Every member has a field officer (tblMembers.OfficerID, else the collector of the
'     member's area). Transfers keep their history in tblOfficerHistory (modMembers).
'   * Fld_DueRows: who must pay on a date, by officer and/or group (area), with loan
'     instalment, loan arrears, compulsory savings and DPS dues - used by the printable
'     collection sheet, the bulk entry screen and the follow-up list.
'   * Officer figures: assigned members, targets (tblTargets), collection (receipts
'     carry OfficerID), achievement, dues, overdue, defaulters; the dashboard leaderboard.
' Officers are staff (tblStaff); "officer" filters in reports use the staff ID.
'===============================================================================
Option Explicit

' Column positions of Fld_DueRows
Public Const FD_MEMID As Long = 1, FD_NO As Long = 2, FD_NAME As Long = 3, FD_MOBILE As Long = 4
Public Const FD_LOANID As Long = 5, FD_LOANNO As Long = 6, FD_EMI As Long = 7, FD_ARREAR As Long = 8
Public Const FD_SAVID As Long = 9, FD_SAVDUE As Long = 10, FD_DPSID As Long = 11, FD_DPSDUE As Long = 12
Public Const FD_TOTAL As Long = 13, FD_OFFICER As Long = 14, FD_COLS As Long = 14

' Staff ID linked to the logged-in user (tblUsers.StaffID), "" when none.
Public Function Fld_MyStaffID() As String
    Dim u As Object
    If LenB(Sec_UserID()) = 0 Then Exit Function
    Set u = Data_GetRecord("tblUsers", Sec_UserID())
    If Not u Is Nothing Then Fld_MyStaffID = NzStr(u("StaffID"))
End Function

Public Function Fld_OfficerName(ByVal staffID As String) As String
    Fld_OfficerName = Staff_Name(staffID)
    If LenB(Fld_OfficerName) = 0 Then Fld_OfficerName = staffID
End Function

' Does a member belong to the filter? officerID / areaID "" = any.
Public Function Fld_InScope(ByVal memberID As String, ByVal officerID As String, ByVal areaID As String) As Boolean
    Dim m As Object
    Set m = Mem_Get(memberID)
    If m Is Nothing Then Exit Function
    If LenB(areaID) > 0 And NzStr(m("AreaID")) <> areaID Then Exit Function
    If LenB(officerID) > 0 And Mem_Officer(memberID) <> officerID Then Exit Function
    Fld_InScope = True
End Function

' Members due on date d (1-based, FD_* columns). onlyDue = False lists every active member in scope.
Public Function Fld_DueRows(ByVal officerID As String, ByVal areaID As String, ByVal d As Date, _
                            Optional ByVal onlyDue As Boolean = True) As Variant
    Dim a As Variant, i As Long, j As Long, n As Long, r() As Variant, mid_ As String, l As Variant
    Dim sid As String, did As String, today As Double, before As Double, k As Long, tot As Double, best As Double
    a = Data_GetAll("tblMembers")
    If IsEmpty(a) Then Exit Function
    ReDim r(1 To UBound(a, 1), 1 To FD_COLS)
    For i = 1 To UBound(a, 1)
        mid_ = NzStr(a(i, 1))
        If NzStr(a(i, Data_Col("tblMembers", "Status"))) = "Active" And NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 Then
            If Fld_InScope(mid_, officerID, areaID) Then
                n = n + 1
                For k = 1 To FD_COLS: r(n, k) = Empty: Next k
                r(n, FD_MEMID) = mid_
                r(n, FD_NO) = NzStr(a(i, Data_Col("tblMembers", "MemberNo")))
                r(n, FD_NAME) = Mem_Name(mid_)
                r(n, FD_MOBILE) = NzStr(a(i, Data_Col("tblMembers", "Mobile")))
                r(n, FD_OFFICER) = Mem_Officer(mid_)
                l = Data_Select("tblLoans", "MemberID", mid_)
                If Not IsEmpty(l) Then                      ' all active loans; the one with the most due is the row's loan
                    best = -1
                    For j = 1 To UBound(l, 1)
                        If NzStr(l(j, Data_Col("tblLoans", "Status"))) = "Active" Then
                            today = Loan_DueNow(NzStr(l(j, 1)), d)
                            before = Loan_DueNow(NzStr(l(j, 1)), d - 1)
                            If before > today Then before = today
                            r(n, FD_EMI) = RoundHalfUp(NzNum(r(n, FD_EMI)) + today - before, 2)
                            r(n, FD_ARREAR) = RoundHalfUp(NzNum(r(n, FD_ARREAR)) + before, 2)
                            If today > best Then
                                best = today
                                r(n, FD_LOANID) = NzStr(l(j, 1)): r(n, FD_LOANNO) = NzStr(l(j, Data_Col("tblLoans", "LoanNo")))
                            End If
                        End If
                    Next j
                End If
                sid = Sav_FindAccount(mid_, "Compulsory")
                If LenB(sid) > 0 Then r(n, FD_SAVID) = sid: r(n, FD_SAVDUE) = Sav_Arrears(sid, d)
                did = Sav_FindAccount(mid_, "DPS")
                If LenB(did) > 0 Then r(n, FD_DPSID) = did: r(n, FD_DPSDUE) = Sav_Arrears(did, d)
                tot = NzNum(r(n, FD_EMI)) + NzNum(r(n, FD_ARREAR)) + NzNum(r(n, FD_SAVDUE)) + NzNum(r(n, FD_DPSDUE))
                r(n, FD_TOTAL) = RoundHalfUp(tot, 2)
                If onlyDue And tot <= 0.001 Then n = n - 1
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant
    ReDim o(1 To n, 1 To FD_COLS)
    For i = 1 To n
        For k = 1 To FD_COLS: o(i, k) = r(i, k): Next k
    Next i
    Fld_DueRows = o
End Function

'--- Officer figures ----------------------------------------------------------------------
' Collection credited to an officer (receipts.OfficerID) between two dates.
Public Function Fld_Collected(ByVal officerID As String, ByVal d1 As Date, ByVal d2 As Date) As Double
    Dim a As Variant, i As Long, cO As Long, cD As Long, cA As Long, cV As Long, dt As Double
    a = Data_GetAll("tblReceipts")
    If IsEmpty(a) Then Exit Function
    cO = Data_Col("tblReceipts", "OfficerID"): cD = Data_Col("tblReceipts", "ReceiptDate")
    cA = Data_Col("tblReceipts", "TotalAmount"): cV = Data_Col("tblReceipts", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And NzStr(a(i, cO)) = officerID Then
            dt = NzNum(a(i, cD))
            If dt >= CDbl(d1) And dt <= CDbl(d2) Then Fld_Collected = Fld_Collected + NzNum(a(i, cA))
        End If
    Next i
    Fld_Collected = RoundHalfUp(Fld_Collected, 2)
End Function

' Target of an officer for a period: targets overlapping [d1, d2] counted pro rata by days.
Public Function Fld_Target(ByVal officerID As String, ByVal d1 As Date, ByVal d2 As Date) As Double
    Dim a As Variant, i As Long, f As Double, tt As Double, o1 As Double, o2 As Double, days As Double
    a = Data_Select("tblTargets", "OfficerID", officerID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        f = NzNum(a(i, Data_Col("tblTargets", "FromDate"))): tt = NzNum(a(i, Data_Col("tblTargets", "ToDate")))
        If tt >= f And f > 0 Then
            o1 = IIf(f > CDbl(d1), f, CDbl(d1)): o2 = IIf(tt < CDbl(d2), tt, CDbl(d2))
            If o2 >= o1 Then
                days = tt - f + 1
                Fld_Target = Fld_Target + NzNum(a(i, Data_Col("tblTargets", "TargetAmount"))) * (o2 - o1 + 1) / days
            End If
        End If
    Next i
    Fld_Target = RoundTaka(Fld_Target)
End Function

' One row per officer: Dictionary keyed by StaffID -> Array(name, members, loans, outstanding, target,
' collected, achievement %, due now, overdue amount, defaulters).
Public Function Fld_OfficerStats(ByVal d1 As Date, ByVal d2 As Date) As Object
    Dim res As Object, st As Variant, i As Long, a As Variant, off As String, v As Variant, lid As String
    Dim days As Long, outP As Double, x As Variant
    Set res = NewDict()
    st = Staff_List(True)
    If Not IsEmpty(st) Then
        For i = 0 To UBound(st, 1)
            res(CStr(st(i, 0))) = Array(CStr(st(i, 1)), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
        Next i
    End If
    a = Data_GetAll("tblMembers")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblMembers", "Status"))) = "Active" And NzNum(a(i, Data_Col("tblMembers", "IsVoid"))) = 0 Then
                off = Mem_Officer(NzStr(a(i, 1)))
                If LenB(off) > 0 Then
                    If Not res.Exists(off) Then res(off) = Array(Fld_OfficerName(off), 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#, 0#)
                    v = res(off): v(1) = v(1) + 1: res(off) = v
                End If
            End If
        Next i
    End If
    a = Data_Select("tblLoans", "Status", "Active")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            lid = NzStr(a(i, 1))
            off = Mem_Officer(NzStr(a(i, Data_Col("tblLoans", "MemberID"))))
            If LenB(off) > 0 And res.Exists(off) Then
                v = res(off)
                v(2) = v(2) + 1
                v(3) = v(3) + Loan_OutstandingPrincipal(lid)
                v(7) = v(7) + Loan_DueNow(lid, d2)
                If Loan_IsBad(lid, d2, days, outP) Then v(8) = v(8) + outP: v(9) = v(9) + 1
                res(off) = v
            End If
        Next i
    End If
    For Each v In res.Keys
        off = CStr(v)
        x = res(off)
        x(4) = Fld_Target(off, d1, d2)
        x(5) = Fld_Collected(off, d1, d2)
        If x(4) > 0 Then x(6) = RoundHalfUp(x(5) / x(4) * 100#, 1)
        res(off) = x
    Next v
    Set Fld_OfficerStats = res
End Function

' Collection of one recovery period: loan principal + service charge + penalty received in it.
Public Function Fld_RecoveryCollected(ByVal d1 As Date, ByVal d2 As Date) As Double
    Dim a As Variant, i As Long, h As Object, cR As Long, cT As Long, cA As Long, cV As Long, rd As Object
    a = Data_GetAll("tblReceiptLines")
    If IsEmpty(a) Then Exit Function
    cR = Data_Col("tblReceiptLines", "ReceiptID"): cT = Data_Col("tblReceiptLines", "LineType")
    cA = Data_Col("tblReceiptLines", "Amount"): cV = Data_Col("tblReceiptLines", "IsVoid")
    Set h = NewDict()
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 Then
            Select Case NzStr(a(i, cT))
                Case "LoanPrincipal", "LoanSC", "Penalty"
                    If Not h.Exists(NzStr(a(i, cR))) Then
                        Set rd = Data_GetRecord("tblReceipts", NzStr(a(i, cR)))
                        h(NzStr(a(i, cR))) = 0
                        If Not rd Is Nothing Then h(NzStr(a(i, cR))) = NzNum(rd("ReceiptDate"))
                    End If
                    If h(NzStr(a(i, cR))) >= CDbl(d1) And h(NzStr(a(i, cR))) <= CDbl(d2) Then Fld_RecoveryCollected = Fld_RecoveryCollected + NzNum(a(i, cA))
            End Select
        End If
    Next i
    Fld_RecoveryCollected = RoundHalfUp(Fld_RecoveryCollected, 2)
End Function

' Missed instalments of a loan up to asOf (due and not fully paid).
Public Function Fld_MissedCount(ByVal loanID As String, ByVal asOf As Date) As Long
    Dim a As Variant, i As Long
    a = Data_Select("tblLoanSchedule", "LoanID", loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblLoanSchedule", "DueDate"))) < CDbl(asOf) Then
            If NzNum(a(i, Data_Col("tblLoanSchedule", "PrincipalDue"))) + NzNum(a(i, Data_Col("tblLoanSchedule", "ServiceChargeDue"))) _
               - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidPrincipal"))) - NzNum(a(i, Data_Col("tblLoanSchedule", "PaidSC"))) > 0.001 Then
                Fld_MissedCount = Fld_MissedCount + 1
            End If
        End If
    Next i
End Function

' Latest follow-up row of a loan (Nothing when none).
Public Function Fld_LastFollowUp(ByVal loanID As String) As Object
    Dim a As Variant, i As Long, best As Long, bd As Double
    a = Data_Select("tblFollowUp", "LoanID", loanID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblFollowUp", "FollowDate"))) >= bd Then bd = NzNum(a(i, Data_Col("tblFollowUp", "FollowDate"))): best = i
    Next i
    If best > 0 Then Set Fld_LastFollowUp = Data_GetRecord("tblFollowUp", NzStr(a(best, 1)))
End Function

' Bulk member transfer between officers (record editor action in the officer screen).
Public Function Fld_TransferAll(ByVal fromOfficer As String, ByVal toOfficer As String, ByVal onDate As Date, _
                                ByVal note As String, Optional ByVal areaID As String = "") As Long
    If LenB(fromOfficer) = 0 Or LenB(toOfficer) = 0 Or fromOfficer = toOfficer Then Err.Raise vbObjectError + 3500, , T("fld.err.officer")
    Fld_TransferAll = Mem_TransferAll(fromOfficer, toOfficer, onDate, note, areaID)
End Function

' Follow-up note: fills the loan (the member's active loan when none given), the officer,
' days late and amount due as of the follow-up date.
Public Sub Fld_FillFollowUp(ByVal rec As Object)
    Dim a As Variant, i As Long, od As Double, lid As String, d As Date
    d = Date
    If IsDateValue(rec("FollowDate")) Then d = CDate(rec("FollowDate"))
    lid = NzStr(rec("LoanID"))
    If LenB(lid) = 0 Then
        a = Data_Select("tblLoans", "MemberID", NzStr(rec("MemberID")))
        If Not IsEmpty(a) Then
            For i = 1 To UBound(a, 1)
                If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then lid = NzStr(a(i, 1)): Exit For
            Next i
        End If
        rec("LoanID") = lid
    End If
    If LenB(NzStr(rec("OfficerID"))) = 0 Then rec("OfficerID") = Mem_Officer(NzStr(rec("MemberID")))
    If LenB(NzStr(rec("Status"))) = 0 Then rec("Status") = IIf(IsDateValue(rec("PromiseDate")), "Promised", "Open")
    If LenB(lid) > 0 Then
        rec("DaysLate") = Loan_DaysOverdue(lid, d, od)
        rec("AmountDue") = Loan_DueNow(lid, d)
    End If
End Sub
