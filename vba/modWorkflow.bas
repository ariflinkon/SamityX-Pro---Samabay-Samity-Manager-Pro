Attribute VB_Name = "modWorkflow"
'===============================================================================
' modWorkflow (v1.8.0) - approval step: Pending -> Approved.
' With Settings > ApprovalWorkflow on, new members, new DPS / FDR / voluntary accounts
' and savings withdrawals wait for approval; loans always do (Applied -> Approved by
' resolution in the loan screen). The approval screen (frmApprovals) lists everything
' pending; the dashboard shows the count.
' Item kinds: MEM (member), SAV (savings account), WDR (withdrawal request), LOAN,
' COLL (v2.1.0: a field officer's collection waiting for the Admin, modFieldApproval).
'===============================================================================
Option Explicit

' 0-based rows (kind, id, date, member no + name, description, amount) of pending items.
Public Function Wf_Pending() As Variant
    Dim c As New Collection, a As Variant, i As Long, r() As Variant, it As Variant, mid_ As String
    a = Data_Select("tblMembers", "Status", "Pending")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            mid_ = NzStr(a(i, 1))
            c.Add Array("MEM", mid_, FmtDate(a(i, Data_Col("tblMembers", "AdmissionDate"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                        T("appr.k.MEM"), "")
        Next i
    End If
    a = Data_Select("tblSavingsAcc", "ApprovalStatus", "Pending")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            mid_ = NzStr(a(i, Data_Col("tblSavingsAcc", "MemberID")))
            c.Add Array("SAV", NzStr(a(i, 1)), FmtDate(a(i, Data_Col("tblSavingsAcc", "OpenDate"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                        T("appr.k.SAV") & " " & ListLabel("SavingsProduct", NzStr(a(i, Data_Col("tblSavingsAcc", "Product")))) & " " & _
                        NzStr(a(i, Data_Col("tblSavingsAcc", "AccountNo"))), FmtMoney(NzNum(a(i, Data_Col("tblSavingsAcc", "InstAmount"))), False))
        Next i
    End If
    a = Data_Select("tblWithdrawReq", "Status", "Pending")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            mid_ = NzStr(a(i, Data_Col("tblWithdrawReq", "MemberID")))
            c.Add Array("WDR", NzStr(a(i, 1)), FmtDate(a(i, Data_Col("tblWithdrawReq", "ReqDate"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                        T("appr.k.WDR") & " " & Rcpt_LineLabel("Savings", NzStr(a(i, Data_Col("tblWithdrawReq", "SavAccID")))), _
                        FmtMoney(NzNum(a(i, Data_Col("tblWithdrawReq", "Amount"))), False))
        Next i
    End If
    a = Data_Select("tblLoans", "Status", "Applied")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            mid_ = NzStr(a(i, Data_Col("tblLoans", "MemberID")))
            c.Add Array("LOAN", NzStr(a(i, 1)), FmtDate(a(i, Data_Col("tblLoans", "ApplyDate"))), Mem_No(mid_) & " " & Mem_Name(mid_), _
                        T("appr.k.LOAN") & " " & NzStr(a(i, Data_Col("tblLoans", "LoanNo"))), _
                        FmtMoney(NzNum(a(i, Data_Col("tblLoans", "AppliedAmount"))), False))
        Next i
    End If
    a = Fa_PendingRows()                              ' v2.1.0 field collections (already 0-based rows)
    If Not IsEmpty(a) Then
        For i = 0 To UBound(a, 1)
            c.Add Array(a(i, 0), a(i, 1), a(i, 2), a(i, 3), a(i, 4), a(i, 5))
        Next i
    End If
    If c.Count = 0 Then Exit Function
    ReDim r(0 To c.Count - 1, 0 To 5)
    i = 0
    For Each it In c
        r(i, 0) = it(0): r(i, 1) = it(1): r(i, 2) = it(2): r(i, 3) = it(3): r(i, 4) = it(4): r(i, 5) = it(5)
        i = i + 1
    Next it
    Wf_Pending = r
End Function

Public Function Wf_PendingCount() As Long
    Dim a As Variant
    a = Wf_Pending()
    If Not IsEmpty(a) Then Wf_PendingCount = UBound(a, 1) + 1
End Function

' Approves or rejects one item. Loans are approved in the loan screen (resolution number).
' Returns a VoucherID when a withdrawal was paid, else "". COLL: Admin only; returns "".
Public Function Wf_Decide(ByVal kind As String, ByVal id As String, ByVal approve As Boolean, _
                          ByVal cashAccount As String, ByVal onDate As Date, ByVal note As String) As String
    If Not Sec_Require("APPROVE") Then Exit Function
    Select Case kind
        Case "MEM"
            If approve Then Mem_Approve id Else Mem_Reject id, note
        Case "SAV": Sav_Approve id, approve
        Case "WDR": Wf_Decide = Sav_DecideWithdraw(id, approve, cashAccount, onDate)
        Case "COLL"
            If Not Fa_CanDecide() Then Err.Raise vbObjectError + 3701, , T("fa.err.adminonly")
            If approve Then Fa_Approve id, note Else Fa_Reject id, note
        Case "LOAN"
            If approve Then
                Err.Raise vbObjectError + 3600, , T("appr.err.loanscreen")
            Else
                Loan_Reject id, note
            End If
    End Select
End Function
