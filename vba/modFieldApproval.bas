Attribute VB_Name = "modFieldApproval"
'===============================================================================
' modFieldApproval (v2.1.0) - collections entered by field officers wait for the Admin.
' Settings > FieldEntryApproval (on by default): a Collector's collection (one-member screen or the
' bulk entry sheet) is checked like a real receipt (Rcpt_Post checkOnly) and then kept in
' tblPendingReceipts / tblPendingReceiptLines with Status "Pending". Nothing reaches the vouchers,
' cash book, trial balance, loan schedules, savings balances or the dashboard figures.
' FieldApprovalAccountant on: Accountants' collections wait too. The Admin's own entries post at once.
' In Approvals (Admin only for these items) the Admin sees each one with its lines, may correct a
' line amount (audit log keeps old -> new and the reason; OrigAmount keeps the officer's figure),
' then approves (the normal receipt is posted on the collection date, CollectedBy = the officer)
' or rejects with a reason (the ledger is never touched). "Approve all" does the day's list at once.
' Kind in the approvals list: COLL.
'===============================================================================
Option Explicit

Public Const FA_PENDING As String = "Pending"
Public Const FA_APPROVED As String = "Approved"
Public Const FA_REJECTED As String = "Rejected"

' True when an entry by this role must wait for the Admin. role "#" = the signed-in user; nobody
' signed in (build, tests, system jobs) and the Admin post at once.
Public Function Fa_Required(Optional ByVal role As String = "#") As Boolean
    If role = "#" Then
        If Not Sec_IsLoggedIn() Then Exit Function
        role = Sec_Role()
    End If
    If Setting_Get("FieldEntryApproval", "1") <> "1" Then Exit Function
    Select Case role
        Case ROLE_COLLECTOR: Fa_Required = True
        Case ROLE_ACCOUNTANT: Fa_Required = (Setting_Get("FieldApprovalAccountant", "0") = "1")
    End Select
End Function

' Approving / rejecting / correcting field collections: the Admin only (nobody signed in = tests).
Private Sub RequireAdmin()
    If Sec_IsLoggedIn() Then
        If Sec_Role() <> ROLE_ADMIN Then Err.Raise vbObjectError + 3701, , T("fa.err.adminonly")
    End If
End Sub

Public Function Fa_CanDecide() As Boolean
    If Not Sec_IsLoggedIn() Then Fa_CanDecide = True Else Fa_CanDecide = (Sec_Role() = ROLE_ADMIN)
End Function

' Saves a collection for approval (same hdr / lines as Rcpt_Post). Every check of a real receipt
' runs first, so a wrong amount or a closed account is reported now. Returns the PendingID.
Public Function Fa_Submit(ByVal hdr As Object, ByVal lines As Collection, Optional ByVal role As String = "#") As String
    Dim h As Object, ln As Object, pl As Collection, d As Object, pid As String, total As Currency
    Dim memberID As String, cashAcc As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3700, , T("post.err.licence")
    If role = "#" Then role = Sec_Role()
    Rcpt_Post hdr, lines, True                       ' raises with the same message a posting would give
    memberID = NzStr(hdr("MemberID"))
    cashAcc = NzStr(hdr("CashBankAccount"))
    If LenB(cashAcc) = 0 Then cashAcc = PayModeAccount(NzStr(hdr("PayMode")))
    pid = Data_NextID("tblPendingReceipts")
    Set pl = New Collection
    For Each ln In lines
        Set d = NewDict()
        d("PendingID") = pid: d("LineType") = NzStr(ln("LineType")): d("RefID") = NzStr(ln("RefID"))
        d("Qty") = NzNum(ln("Qty")): d("Amount") = RoundHalfUp(NzNum(ln("Amount")), 2)
        d("OrigAmount") = d("Amount"): d("AccountCode") = NzStr(ln("AccountCode")): d("Note") = NzStr(ln("Note"))
        total = total + CCur(d("Amount"))
        pl.Add d
    Next ln
    Set h = NewDict()
    h("PendingID") = pid
    h("ReceiptDate") = CDate(hdr("ReceiptDate"))
    h("MemberID") = memberID
    If LenB(memberID) > 0 Then h("PayerName") = Mem_Name(memberID) Else h("PayerName") = NzStr(hdr("PayerName"))
    h("PayMode") = NzStr(hdr("PayMode")): h("CashBankAccount") = cashAcc: h("TrxRef") = Trim$(NzStr(hdr("TrxRef")))
    h("TotalAmount") = CDbl(total): h("Note") = NzStr(hdr("Note"))
    If hdr.Exists("OfficerID") Then h("OfficerID") = NzStr(hdr("OfficerID"))
    If LenB(NzStr(h("OfficerID"))) = 0 And LenB(memberID) > 0 Then h("OfficerID") = Mem_Officer(memberID)
    h("SubmittedBy") = Sec_UserName(): h("SubmittedRole") = role: h("SubmittedAt") = CDbl(Now)
    h("Status") = FA_PENDING
    Data_AddMany "tblPendingReceiptLines", pl
    Data_Add "tblPendingReceipts", h
    Audit_Log "SUBMIT", "PendingReceipt", pid, Mem_No(memberID) & " " & CStr(CDbl(total))
    Fa_Submit = pid
End Function

' Lines of a pending collection as Rcpt_NewLine dictionaries (+ LineID, OrigAmount).
Public Function Fa_Lines(ByVal pendingID As String) As Collection
    Dim a As Variant, i As Long, c As New Collection, d As Object
    a = Data_Select("tblPendingReceiptLines", "PendingID", pendingID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Set d = Rcpt_NewLine(NzStr(a(i, Data_Col("tblPendingReceiptLines", "LineType"))), _
                NzNum(a(i, Data_Col("tblPendingReceiptLines", "Amount"))), NzStr(a(i, Data_Col("tblPendingReceiptLines", "RefID"))), _
                CLng(NzNum(a(i, Data_Col("tblPendingReceiptLines", "Qty")))), NzStr(a(i, Data_Col("tblPendingReceiptLines", "AccountCode"))), _
                NzStr(a(i, Data_Col("tblPendingReceiptLines", "Note"))))
            d("LineID") = NzStr(a(i, 1))
            d("OrigAmount") = NzNum(a(i, Data_Col("tblPendingReceiptLines", "OrigAmount")))
            c.Add d
        Next i
    End If
    Set Fa_Lines = c
End Function

Private Function PendingHeader(ByVal pendingID As String) As Object
    Dim h As Object
    Set h = Data_GetRecord("tblPendingReceipts", pendingID)
    If h Is Nothing Then Err.Raise vbObjectError + 3702, , T("appr.err.notfound")
    If NzNum(h("IsVoid")) <> 0 Or NzStr(h("Status")) <> FA_PENDING Then Err.Raise vbObjectError + 3703, , T("appr.err.notpending")
    Set PendingHeader = h
End Function

Private Function ReceiptHeader(ByVal h As Object) As Object
    Dim r As Object
    Set r = NewDict()
    r("ReceiptDate") = CDate(h("ReceiptDate")): r("MemberID") = NzStr(h("MemberID"))
    r("PayerName") = NzStr(h("PayerName")): r("PayMode") = NzStr(h("PayMode"))
    r("CashBankAccount") = NzStr(h("CashBankAccount")): r("TrxRef") = NzStr(h("TrxRef"))
    r("Note") = NzStr(h("Note")): r("OfficerID") = NzStr(h("OfficerID")): r("CollectedBy") = NzStr(h("SubmittedBy"))
    Set ReceiptHeader = r
End Function

' Approves: posts the real receipt (voucher, loan / savings / bill records) on the collection date.
' Returns the ReceiptID. A problem (period locked, loan already paid ...) leaves the item pending.
Public Function Fa_Approve(ByVal pendingID As String, Optional ByVal note As String = "") As String
    Dim h As Object, lines As Collection, ln As Object, hdr As Object, rid As String, d As Object, sid As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3700, , T("post.err.licence")
    RequireAdmin
    Set h = PendingHeader(pendingID)
    Set lines = Fa_Lines(pendingID)
    If lines.Count = 0 Then Err.Raise vbObjectError + 3704, , T("rcpt.err.nolines")
    Set hdr = ReceiptHeader(h)
    Rcpt_Post hdr, lines, True                       ' check first: nothing is opened when it would fail
    For Each ln In lines                             ' "new voluntary savings": the account opens now
        If NzStr(ln("LineType")) = "Savings" And NzStr(ln("RefID")) = RCPT_NEWVOL Then
            If LenB(sid) = 0 Then sid = Sav_FindAccount(NzStr(h("MemberID")), "Voluntary")
            If LenB(sid) = 0 Then sid = Sav_Open(NzStr(h("MemberID")), "Voluntary", 0, 0, Easy_LastRate("Voluntary"), CDate(h("ReceiptDate")))
            ln("RefID") = sid
        End If
    Next ln
    rid = Rcpt_Post(hdr, lines)
    Set d = NewDict()
    d("Status") = FA_APPROVED: d("ReviewedBy") = Sec_UserName(): d("ReviewedAt") = CDbl(Now)
    d("ReviewNote") = Left$(Trim$(note), 200): d("ApprovedReceiptID") = rid
    Data_Update "tblPendingReceipts", pendingID, d
    Audit_Log "APPROVE", "PendingReceipt", pendingID, NzStr(Data_GetRecord("tblReceipts", rid)("ReceiptNo")) & " " & _
        CStr(NzNum(h("TotalAmount"))) & " " & T("fa.by.short") & " " & NzStr(h("SubmittedBy"))
    Fa_Approve = rid
End Function

' Rejects with a reason. The ledger is not touched.
Public Sub Fa_Reject(ByVal pendingID As String, ByVal reason As String)
    Dim h As Object, d As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3700, , T("post.err.licence")
    RequireAdmin
    If LenB(Trim$(reason)) = 0 Then Err.Raise vbObjectError + 3705, , T("fa.err.reason")
    Set h = PendingHeader(pendingID)
    Set d = NewDict()
    d("Status") = FA_REJECTED: d("ReviewedBy") = Sec_UserName(): d("ReviewedAt") = CDbl(Now)
    d("ReviewNote") = Left$(Trim$(reason), 200)
    Data_Update "tblPendingReceipts", pendingID, d
    Audit_Log "REJECT", "PendingReceipt", pendingID, CStr(NzNum(h("TotalAmount"))) & ": " & Trim$(reason)
End Sub

' The Admin corrects one line's amount before approving (typing mistake of the officer). The new
' set of lines is checked like a receipt first; the audit log keeps old -> new and the reason.
Public Sub Fa_SetLineAmount(ByVal lineID As String, ByVal newAmount As Double, ByVal reason As String)
    Dim ln As Object, h As Object, lines As Collection, x As Object, total As Currency, d As Object, oldAmt As Double
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3700, , T("post.err.licence")
    RequireAdmin
    newAmount = RoundHalfUp(newAmount, 2)
    If newAmount <= 0 Then Err.Raise vbObjectError + 3706, , T("rcpt.err.amount")
    Set ln = Data_GetRecord("tblPendingReceiptLines", lineID)
    If ln Is Nothing Then Err.Raise vbObjectError + 3702, , T("appr.err.notfound")
    If NzNum(ln("IsVoid")) <> 0 Then Err.Raise vbObjectError + 3702, , T("appr.err.notfound")
    Set h = PendingHeader(NzStr(ln("PendingID")))
    oldAmt = NzNum(ln("Amount"))
    If Abs(oldAmt - newAmount) < 0.005 Then Exit Sub
    Set lines = Fa_Lines(NzStr(ln("PendingID")))
    For Each x In lines
        If NzStr(x("LineID")) = lineID Then x("Amount") = newAmount
        total = total + CCur(x("Amount"))
    Next x
    Rcpt_Post ReceiptHeader(h), lines, True
    Set d = NewDict(): d("Amount") = newAmount
    Data_Update "tblPendingReceiptLines", lineID, d
    Set d = NewDict(): d("TotalAmount") = CDbl(total)
    Data_Update "tblPendingReceipts", NzStr(ln("PendingID")), d
    Audit_Log "EDIT", "PendingReceipt", NzStr(ln("PendingID")), Rcpt_LineLabel(NzStr(ln("LineType")), NzStr(ln("RefID"))) & ": " & _
        CStr(oldAmt) & " -> " & CStr(newAmount) & IIf(LenB(Trim$(reason)) > 0, " (" & Trim$(reason) & ")", "")
End Sub

' 0-based rows like Wf_Pending: COLL, PendingID, date, member no + name, description, amount.
Public Function Fa_PendingRows() As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant, mid_ As String, lines As Object, pid As String
    Dim b As Variant, k As String, lbl As String
    a = Data_Select("tblPendingReceipts", "Status", FA_PENDING)
    If IsEmpty(a) Then Exit Function
    Set lines = NewDict()                                     ' one pass over the lines: PendingID -> "x 100, y 50"
    b = Data_GetAll("tblPendingReceiptLines")
    If Not IsEmpty(b) Then
        For i = 1 To UBound(b, 1)
            If NzNum(b(i, Data_Col("tblPendingReceiptLines", "IsVoid"))) = 0 Then
                k = NzStr(b(i, Data_Col("tblPendingReceiptLines", "PendingID")))
                lbl = NzStr(b(i, Data_Col("tblPendingReceiptLines", "RefID")))
                If lbl = RCPT_NEWVOL Then
                    lbl = T("easy.newvol")
                Else
                    lbl = Rcpt_LineLabel(NzStr(b(i, Data_Col("tblPendingReceiptLines", "LineType"))), lbl)
                End If
                lbl = lbl & " " & FmtMoney(NzNum(b(i, Data_Col("tblPendingReceiptLines", "Amount"))), False)
                If lines.Exists(k) Then lines(k) = lines(k) & ", " & lbl Else lines(k) = lbl
            End If
        Next i
    End If
    ReDim r(0 To UBound(a, 1) - 1, 0 To 5)
    For i = 1 To UBound(a, 1)
        pid = NzStr(a(i, 1))
        mid_ = NzStr(a(i, Data_Col("tblPendingReceipts", "MemberID")))
        r(n, 0) = "COLL": r(n, 1) = pid
        r(n, 2) = FmtDate(a(i, Data_Col("tblPendingReceipts", "ReceiptDate")))
        If LenB(mid_) > 0 Then r(n, 3) = Mem_No(mid_) & " " & Mem_Name(mid_) Else r(n, 3) = NzStr(a(i, Data_Col("tblPendingReceipts", "PayerName")))
        r(n, 4) = T("appr.k.COLL") & " (" & T("fa.by.short") & " " & NzStr(a(i, Data_Col("tblPendingReceipts", "SubmittedBy"))) & "): " & NzStr(lines(pid))
        r(n, 5) = FmtMoney(NzNum(a(i, Data_Col("tblPendingReceipts", "TotalAmount"))), False)
        n = n + 1
    Next i
    Fa_PendingRows = r
End Function

Public Function Fa_PendingCount() As Long
    Dim a As Variant
    a = Data_Select("tblPendingReceipts", "Status", FA_PENDING)
    If Not IsEmpty(a) Then Fa_PendingCount = UBound(a, 1)
End Function

Public Function Fa_PendingTotal() As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblPendingReceipts", "Status", FA_PENDING)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Fa_PendingTotal = Fa_PendingTotal + NzNum(a(i, Data_Col("tblPendingReceipts", "TotalAmount")))
    Next i
    Fa_PendingTotal = RoundHalfUp(Fa_PendingTotal, 2)
End Function

' Approves every pending collection in ids (Collection of PendingIDs). Returns the number approved;
' errs collects "member: message" for the ones that stayed pending.
Public Function Fa_ApproveMany(ByVal ids As Collection, ByRef errs As String) As Long
    Dim id As Variant, h As Object, msg As String
    For Each id In ids
        msg = ""
        On Error Resume Next
        Err.Clear
        Fa_Approve CStr(id)
        If Err.Number <> 0 Then msg = Err.Description
        On Error GoTo 0
        If LenB(msg) > 0 Then
            Set h = Data_GetRecord("tblPendingReceipts", CStr(id))
            If h Is Nothing Then
                errs = errs & CStr(id) & ": " & msg & vbLf
            Else
                errs = errs & Mem_No(NzStr(h("MemberID"))) & " " & NzStr(h("PayerName")) & ": " & msg & vbLf
            End If
        Else
            Fa_ApproveMany = Fa_ApproveMany + 1
        End If
    Next id
End Function
