Attribute VB_Name = "modMeetings"
'===============================================================================
' modMeetings - managing committee, meetings (committee / AGM / special) and the
' resolution book. Resolution numbers are referenced by loan approvals, share
' transfers, write-offs and the year-end profit distribution.
'===============================================================================
Option Explicit

Public Function Cmt_Save(ByVal rec As Object, Optional ByVal id As String = "") As String
    Dim ch As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2900, , T("post.err.licence")
    rec("Name_bn") = Trim$(NzStr(rec("Name_bn")))
    If LenB(rec("Name_bn")) = 0 Then Err.Raise vbObjectError + 2901, , T("cmt.err.name")
    If Not IsDateValue(rec("TermStart")) Then Err.Raise vbObjectError + 2902, , T("post.err.date")
    If IsDateValue(rec("TermEnd")) Then
        If CDate(rec("TermEnd")) < CDate(rec("TermStart")) Then Err.Raise vbObjectError + 2902, , T("post.err.date")
    End If
    If LenB(NzStr(rec("IsActive"))) = 0 Then rec("IsActive") = 1
    If LenB(id) = 0 Then
        id = Data_Add("tblCommittee", rec)
        Audit_Log "CREATE", "Committee", id, NzStr(rec("Post")) & " " & NzStr(rec("Name_bn"))
    Else
        ch = Data_Update("tblCommittee", id, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "Committee", id, ch
    End If
    Cmt_Save = id
End Function

' Name of a committee person (v1.12.0 register); old rows and old meeting chairs may still hold a
' customer member ID, which is shown by the member's name.
Public Function Cmt_Name(ByVal id As String) As String
    Dim r As Object
    If LenB(id) = 0 Then Exit Function
    Set r = Data_GetRecord("tblCommittee", id)
    If Not r Is Nothing Then
        Cmt_Name = NzStr(r("Name_bn"))
        If LenB(Cmt_Name) = 0 Then Cmt_Name = Mem_Name(NzStr(r("MemberID")))
    Else
        Cmt_Name = Mem_Name(id)
    End If
End Function

' Active committee for a pick list: CommitteeID, "post: name".
Public Function Cmt_PickList() As Variant
    Dim a As Variant, i As Long, r() As Variant
    a = Data_Select("tblCommittee", "IsActive", 1)
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 1)
    For i = 1 To UBound(a, 1)
        r(i - 1, 0) = NzStr(a(i, 1))
        r(i - 1, 1) = ListLabel("CommitteePost", NzStr(a(i, Data_Col("tblCommittee", "Post")))) & ": " & Cmt_Name(NzStr(a(i, 1)))
    Next i
    Cmt_PickList = r
End Function

Public Function Mtg_Save(ByVal rec As Object, Optional ByVal id As String = "") As String
    Dim ch As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2900, , T("post.err.licence")
    If Not IsDateValue(rec("MeetingDate")) Then Err.Raise vbObjectError + 2902, , T("post.err.date")
    If LenB(NzStr(rec("MeetingType"))) = 0 Then rec("MeetingType") = "Committee"
    If LenB(id) = 0 Then
        If LenB(NzStr(rec("MeetingNo"))) = 0 Then rec("MeetingNo") = Seq_NextAuto("DOC.Meeting." & FYLabel(CDate(rec("MeetingDate"))), "M-" & FYLabel(CDate(rec("MeetingDate"))) & "-", 3)
        id = Data_Add("tblMeetings", rec)
        Audit_Log "CREATE", "Meeting", id, NzStr(rec("MeetingNo"))
    Else
        ch = Data_Update("tblMeetings", id, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "Meeting", id, ch
    End If
    Mtg_Save = id
End Function

' Resolution numbers are unique; returns ResolutionID.
Public Function Res_Save(ByVal rec As Object, Optional ByVal id As String = "") As String
    Dim ch As String, r As Long
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2900, , T("post.err.licence")
    rec("ResolutionNo") = Trim$(NzStr(rec("ResolutionNo")))
    If LenB(rec("ResolutionNo")) = 0 Then Err.Raise vbObjectError + 2903, , T("shr.err.resolution")
    If Not IsDateValue(rec("ResDate")) Then Err.Raise vbObjectError + 2902, , T("post.err.date")
    r = Data_FindRow("tblResolutions", "ResolutionNo", rec("ResolutionNo"))
    If r > 0 Then
        If NzStr(Data_Lo("tblResolutions").DataBodyRange.Cells(r, 1).Value2) <> id Then Err.Raise vbObjectError + 2904, , T("res.err.dup")
    End If
    If LenB(id) = 0 Then
        id = Data_Add("tblResolutions", rec)
        Audit_Log "CREATE", "Resolution", id, NzStr(rec("ResolutionNo"))
    Else
        ch = Data_Update("tblResolutions", id, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "Resolution", id, ch
    End If
    Res_Save = id
End Function

' v1.12.0: Settings > Rules "CommitteeEnabled". Off (default for small samities): no committee,
' meeting or decision menus, and loans, shares and the year end do not ask for a decision number.
Public Function Committee_On() As Boolean
    Committee_On = (Setting_Get("CommitteeEnabled", "0") = "1")
End Function

' Decisions for a pick list: ResolutionNo, "date  subject" (newest first is not needed: few rows).
Public Function Res_List() As Variant
    Dim a As Variant, i As Long, r() As Variant
    a = Data_GetAll("tblResolutions")
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 1)
    For i = 1 To UBound(a, 1)
        r(i - 1, 0) = NzStr(a(i, Data_Col("tblResolutions", "ResolutionNo")))
        r(i - 1, 1) = FmtDate(a(i, Data_Col("tblResolutions", "ResDate"))) & "  " & NzStr(a(i, Data_Col("tblResolutions", "Subject")))
    Next i
    Res_List = r
End Function

' Turns a decision-number text box (now a combo box) into a pick list of the recorded decisions;
' typing a number still works.
Public Sub Res_FillCombo(ByVal cbo As Object)
    Dim v As Variant
    On Error Resume Next
    cbo.Clear
    cbo.ColumnCount = 2: cbo.BoundColumn = 1: cbo.TextColumn = 1
    cbo.ColumnWidths = "90 pt;260 pt": cbo.ListWidth = 360
    cbo.Style = 0                                       ' a list to pick from, or type
    v = Res_List()
    If Not IsEmpty(v) Then cbo.List = v
End Sub

Public Function Res_Exists(ByVal resolutionNo As String) As Boolean
    Res_Exists = (Data_FindRow("tblResolutions", "ResolutionNo", Trim$(resolutionNo)) > 0)
End Function

' Current committee: 0-based 2D (CommitteeID, post label, member name, term)
Public Function Cmt_Current(ByVal asOf As Date) As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant, te As Variant
    a = Data_Select("tblCommittee", "IsActive", 1)
    If IsEmpty(a) Then a = Data_Select("tblCommittee", "IsActive", "1")
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 3)
    For i = 1 To UBound(a, 1)
        te = a(i, Data_Col("tblCommittee", "TermEnd"))
        If NzNum(te) = 0 Or NzNum(te) >= CDbl(asOf) Then
            r(n, 0) = NzStr(a(i, 1))
            r(n, 1) = ListLabel("CommitteePost", NzStr(a(i, Data_Col("tblCommittee", "Post"))))
            r(n, 2) = Cmt_Name(NzStr(a(i, 1)))
            r(n, 3) = FmtDate(a(i, Data_Col("tblCommittee", "TermStart"))) & " - " & FmtDate(te)
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant, j As Long
    ReDim o(0 To n - 1, 0 To 3)
    For i = 0 To n - 1
        For j = 0 To 3: o(i, j) = r(i, j): Next j
    Next i
    Cmt_Current = o
End Function
