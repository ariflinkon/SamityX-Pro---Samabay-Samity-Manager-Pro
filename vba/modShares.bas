Attribute VB_Name = "modShares"
'===============================================================================
' modShares - share capital. Buy is recorded by modReceipts (cash in);
' transfer between members is a journal on 3101 with member sub-ledgers;
' refund (exit) is a payment. Holdings = Buy + TransferIn - TransferOut - Refund.
'===============================================================================
Option Explicit

Public Function ACC_SHARE() As String
    ACC_SHARE = Acc_For("SHARE_CAPITAL")
End Function

Public Function Shr_FaceValue() As Double
    Shr_FaceValue = Val(Setting_Get("ShareFaceValue", "100"))
    If Shr_FaceValue <= 0 Then Shr_FaceValue = 100
End Function

' Shares held (quantity) by a member up to asOf (default: all).
Public Function Shr_Qty(ByVal memberID As String, Optional ByVal asOf As Variant) As Long
    Dim a As Variant, i As Long, cM As Long, cT As Long, cQ As Long, cD As Long, cV As Long, q As Long
    a = Data_GetAll("tblShareTxn")
    If IsEmpty(a) Then Exit Function
    cM = Data_Col("tblShareTxn", "MemberID"): cT = Data_Col("tblShareTxn", "TxnType")
    cQ = Data_Col("tblShareTxn", "Qty"): cD = Data_Col("tblShareTxn", "TxnDate"): cV = Data_Col("tblShareTxn", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cM)) = memberID And NzNum(a(i, cV)) = 0 Then
            If IsMissing(asOf) Then
                q = q + Shr_Sign(NzStr(a(i, cT))) * CLng(NzNum(a(i, cQ)))
            ElseIf NzNum(a(i, cD)) <= CDbl(CDate(asOf)) Then
                q = q + Shr_Sign(NzStr(a(i, cT))) * CLng(NzNum(a(i, cQ)))
            End If
        End If
    Next i
    Shr_Qty = q
End Function

Public Function Shr_Sign(ByVal txnType As String) As Long
    Select Case txnType
        Case "Buy", "TransferIn": Shr_Sign = 1
        Case "TransferOut", "Refund": Shr_Sign = -1
    End Select
End Function

Public Function Shr_Amount(ByVal memberID As String) As Double
    Dim a As Variant, i As Long, cM As Long, cT As Long, cA As Long, cV As Long
    a = Data_GetAll("tblShareTxn")
    If IsEmpty(a) Then Exit Function
    cM = Data_Col("tblShareTxn", "MemberID"): cT = Data_Col("tblShareTxn", "TxnType")
    cA = Data_Col("tblShareTxn", "Amount"): cV = Data_Col("tblShareTxn", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzStr(a(i, cM)) = memberID And NzNum(a(i, cV)) = 0 Then
            Shr_Amount = Shr_Amount + Shr_Sign(NzStr(a(i, cT))) * NzNum(a(i, cA))
        End If
    Next i
End Function

' Record a purchase (voucher is made by the receipt). Returns ShareTxnID.
Public Function Shr_RecordBuy(ByVal memberID As String, ByVal qty As Long, ByVal txnDate As Date, _
                              ByVal receiptID As String, ByVal voucherID As String) As String
    Dim d As Object
    Set d = NewDict()
    d("TxnDate") = txnDate: d("MemberID") = memberID: d("TxnType") = "Buy": d("Qty") = qty
    d("Rate") = Shr_FaceValue(): d("Amount") = RoundHalfUp(qty * Shr_FaceValue(), 2)
    d("CertificateNo") = Seq_Next("DOC.CertificateNo")
    d("ReceiptID") = receiptID: d("VoucherID") = voucherID
    Shr_RecordBuy = Data_Add("tblShareTxn", d)
End Function

' Transfer shares between two members (journal on share capital). Returns VoucherID.
Public Function Shr_Transfer(ByVal fromID As String, ByVal toID As String, ByVal qty As Long, _
                             ByVal txnDate As Date, ByVal resolutionNo As String) As String
    Dim lines As Collection, vid As String, amt As Double, d As Object, cert As String
    If qty <= 0 Then Err.Raise vbObjectError + 2301, , T("shr.err.qty")
    If fromID = toID Then Err.Raise vbObjectError + 2302, , T("shr.err.same")
    If Not Mem_IsActive(toID) Then Err.Raise vbObjectError + 2303, , T("shr.err.toinactive")
    If Shr_Qty(fromID) < qty Then Err.Raise vbObjectError + 2304, , TF("shr.err.notenough", Shr_Qty(fromID))
    If Committee_On() And LenB(Trim$(resolutionNo)) = 0 Then Err.Raise vbObjectError + 2305, , T("shr.err.resolution")
    amt = RoundHalfUp(qty * Shr_FaceValue(), 2)
    Set lines = Post_NewLines()
    Post_AddLine lines, ACC_SHARE, amt, 0, fromID, "Share", fromID
    Post_AddLine lines, ACC_SHARE, 0, amt, toID, "Share", toID
    vid = Post_Voucher(VT_JOURNAL, txnDate, TF("shr.narr.transfer", qty, Mem_Name(fromID), Mem_Name(toID), resolutionNo), _
                       "Shares", fromID, lines)
    cert = Seq_Next("DOC.CertificateNo")
    Set d = NewDict()
    d("TxnDate") = txnDate: d("MemberID") = fromID: d("TxnType") = "TransferOut": d("Qty") = qty
    d("Rate") = Shr_FaceValue(): d("Amount") = amt: d("ToMemberID") = toID: d("VoucherID") = vid
    d("Note") = resolutionNo
    Data_Add "tblShareTxn", d
    Set d = NewDict()
    d("TxnDate") = txnDate: d("MemberID") = toID: d("TxnType") = "TransferIn": d("Qty") = qty
    d("Rate") = Shr_FaceValue(): d("Amount") = amt: d("ToMemberID") = fromID: d("VoucherID") = vid
    d("CertificateNo") = cert: d("Note") = resolutionNo
    Data_Add "tblShareTxn", d
    Shr_Transfer = vid
End Function

' Refund shares (normally on exit). Returns VoucherID.
Public Function Shr_Refund(ByVal memberID As String, ByVal qty As Long, ByVal txnDate As Date, _
                           ByVal cashAccount As String, ByVal note As String) As String
    Dim lines As Collection, vid As String, amt As Double, d As Object
    If qty <= 0 Then Err.Raise vbObjectError + 2301, , T("shr.err.qty")
    If Shr_Qty(memberID) < qty Then Err.Raise vbObjectError + 2304, , TF("shr.err.notenough", Shr_Qty(memberID))
    If Not Acc_IsCashBank(cashAccount) Then Err.Raise vbObjectError + 2306, , T("post.err.cashacc")
    amt = RoundHalfUp(qty * Shr_FaceValue(), 2)
    Set lines = Post_NewLines()
    Post_AddLine lines, ACC_SHARE, amt, 0, memberID, "Share", memberID
    Post_AddLine lines, cashAccount, 0, amt
    vid = Post_Voucher(VT_PAYMENT, txnDate, TF("shr.narr.refund", qty, Mem_Name(memberID)), "Shares", memberID, lines)
    Set d = NewDict()
    d("TxnDate") = txnDate: d("MemberID") = memberID: d("TxnType") = "Refund": d("Qty") = qty
    d("Rate") = Shr_FaceValue(): d("Amount") = amt: d("VoucherID") = vid: d("Note") = note
    Data_Add "tblShareTxn", d
    Shr_Refund = vid
End Function

Public Function Shr_TotalCapital() As Double
    Dim a As Variant, i As Long, cT As Long, cA As Long, cV As Long
    a = Data_GetAll("tblShareTxn")
    If IsEmpty(a) Then Exit Function
    cT = Data_Col("tblShareTxn", "TxnType"): cA = Data_Col("tblShareTxn", "Amount"): cV = Data_Col("tblShareTxn", "IsVoid")
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 Then Shr_TotalCapital = Shr_TotalCapital + Shr_Sign(NzStr(a(i, cT))) * NzNum(a(i, cA))
    Next i
End Function
