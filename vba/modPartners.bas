Attribute VB_Name = "modPartners"
'===============================================================================
' modPartners (v1.8.0) - partners of a micro-credit / partnership samity.
' Partners and their share of profit are kept in tblPartners (names editable, any
' number; five are seeded). Every partner transaction is one voucher in the ledger:
'   Invest           Dr cash/bank           Cr Partners' capital (sub-ledger PartnerID)
'   WithdrawProfit   Dr Partners' drawings  Cr cash/bank
'   WithdrawCapital  Dr Partners' capital   Cr cash/bank
' Balances are always read back from the ledger (never typed). A posted transaction is
' not edited: it is voided, which posts a reversing voucher.
' Shown when SocietyType = MFI or Settings > PartnersEnabled.
'===============================================================================
Option Explicit

Public Function Partner_IsEnabled() As Boolean
    Partner_IsEnabled = (SocietyType() = "MFI") Or (Setting_Get("PartnersEnabled", "0") = "1")
End Function

Public Function Partner_Name(ByVal partnerID As String) As String
    Dim r As Object
    Set r = Data_GetRecord("tblPartners", partnerID)
    If r Is Nothing Then Exit Function
    If Lang_Current() = "en" And LenB(NzStr(r("Name_en"))) > 0 Then Partner_Name = NzStr(r("Name_en")) Else Partner_Name = NzStr(r("Name_bn"))
End Function

' 0-based (PartnerID, name) of active partners in SortOrder.
Public Function Partner_List(Optional ByVal activeOnly As Boolean = True) As Variant
    Dim a As Variant, i As Long, j As Long, n As Long, r() As Variant, so() As Double, cS As Long, cA As Long, cV As Long, tv As Variant
    a = Data_GetAll("tblPartners")
    If IsEmpty(a) Then Exit Function
    cS = Data_Col("tblPartners", "SortOrder"): cA = Data_Col("tblPartners", "IsActive"): cV = Data_Col("tblPartners", "IsVoid")
    ReDim r(1 To UBound(a, 1), 1 To 2): ReDim so(1 To UBound(a, 1))
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And (Not activeOnly Or NzNum(a(i, cA)) <> 0) Then
            n = n + 1
            r(n, 1) = NzStr(a(i, 1)): r(n, 2) = Partner_Name(NzStr(a(i, 1))): so(n) = NzNum(a(i, cS))
        End If
    Next i
    If n = 0 Then Exit Function
    For i = 2 To n
        For j = i To 2 Step -1
            If so(j) >= so(j - 1) Then Exit For
            tv = so(j): so(j) = so(j - 1): so(j - 1) = tv
            tv = r(j, 1): r(j, 1) = r(j - 1, 1): r(j - 1, 1) = tv
            tv = r(j, 2): r(j, 2) = r(j - 1, 2): r(j - 1, 2) = tv
        Next j
    Next i
    Dim o() As Variant
    ReDim o(0 To n - 1, 0 To 1)
    For i = 1 To n: o(i - 1, 0) = r(i, 1): o(i - 1, 1) = r(i, 2): Next i
    Partner_List = o
End Function

' Movement totals of one partner from the ledger up to asOf (optionally from fromDate):
' Dictionary Invest, CapitalOut, ProfitOut, Capital (= Invest - CapitalOut).
Public Function Partner_Totals(ByVal partnerID As String, ByVal asOf As Date, Optional ByVal fromDate As Variant) As Object
    Dim a As Variant, i As Long, r As Object, capAcc As String, drwAcc As String, cA As Long, cT As Long, cS As Long
    Dim cD As Long, cDr As Long, cCr As Long, d As Double, useFrom As Boolean, acc As String, f As Double
    Set r = NewDict()
    r("Invest") = 0#: r("CapitalOut") = 0#: r("ProfitOut") = 0#: r("Capital") = 0#
    capAcc = Acc_For("PARTNER_CAPITAL"): drwAcc = Acc_For("PARTNER_DRAWINGS")
    useFrom = Not IsMissing(fromDate)
    If useFrom Then f = CDbl(CDate(fromDate))   ' VBA And/Or do not short-circuit: never touch a missing fromDate below
    a = Data_GetAll("tblVoucherLines")
    If Not IsEmpty(a) Then
        cA = Data_Col("tblVoucherLines", "AccountCode"): cT = Data_Col("tblVoucherLines", "SubLedgerType")
        cS = Data_Col("tblVoucherLines", "SubLedgerID"): cD = Data_Col("tblVoucherLines", "VoucherDate")
        cDr = Data_Col("tblVoucherLines", "Debit"): cCr = Data_Col("tblVoucherLines", "Credit")
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, cT)) = "Partner" And NzStr(a(i, cS)) = partnerID Then
                d = NzNum(a(i, cD))
                If d <= CDbl(asOf) And (Not useFrom Or d >= f) Then
                    acc = NzStr(a(i, cA))
                    If acc = capAcc Then
                        r("Invest") = r("Invest") + NzNum(a(i, cCr))
                        r("CapitalOut") = r("CapitalOut") + NzNum(a(i, cDr))
                    ElseIf acc = drwAcc Then
                        r("ProfitOut") = r("ProfitOut") + NzNum(a(i, cDr)) - NzNum(a(i, cCr))
                    End If
                End If
            End If
        Next i
    End If
    r("Invest") = RoundHalfUp(r("Invest"), 2): r("CapitalOut") = RoundHalfUp(r("CapitalOut"), 2)
    r("ProfitOut") = RoundHalfUp(r("ProfitOut"), 2)
    r("Capital") = RoundHalfUp(r("Invest") - r("CapitalOut"), 2)
    Set Partner_Totals = r
End Function

Public Function Partner_TotalCapital(ByVal asOf As Date) As Double
    Partner_TotalCapital = -CDbl(Acc_Balance(Acc_For("PARTNER_CAPITAL"), asOf))
End Function

' Posts one partner transaction (record editor tblPartnerTxn). Returns PTxnID.
Public Function Partner_Post(ByVal rec As Object) As String
    Dim p As Object, amt As Double, d As Date, cashAcc As String, lines As Collection, vid As String, id As String
    Dim pt As Object, typ As String, avail As Currency
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3300, , T("post.err.licence")
    Set p = Data_GetRecord("tblPartners", NzStr(rec("PartnerID")))
    If p Is Nothing Then Err.Raise vbObjectError + 3301, , T("ptn.err.partner")
    If NzNum(p("IsActive")) = 0 Then Err.Raise vbObjectError + 3301, , T("ptn.err.partner")
    typ = NzStr(rec("TxnType"))
    Select Case typ
        Case "Invest", "WithdrawProfit", "WithdrawCapital"
        Case Else: Err.Raise vbObjectError + 3302, , T("ptn.err.type")
    End Select
    amt = RoundHalfUp(NzNum(rec("Amount")), 2)
    If amt <= 0 Then Err.Raise vbObjectError + 3303, , T("rcpt.err.amount")
    If Not IsDateValue(rec("TxnDate")) Then Err.Raise vbObjectError + 3304, , T("post.err.date")
    d = CDate(rec("TxnDate"))
    cashAcc = NzStr(rec("CashAccount"))
    If LenB(cashAcc) = 0 Then cashAcc = Acc_For("CASH")
    If Not Acc_IsCashBank(cashAcc) Then Err.Raise vbObjectError + 3305, , T("post.err.cashacc")
    Set lines = Post_NewLines()
    Select Case typ
        Case "Invest"
            Post_AddLine lines, cashAcc, amt, 0
            Post_AddLine lines, Acc_For("PARTNER_CAPITAL"), 0, amt, "", "Partner", NzStr(rec("PartnerID"))
        Case Else
            avail = Acc_Balance(cashAcc, d)
            If CCur(amt) > avail Then Err.Raise vbObjectError + 3306, , TF("ptn.err.cash", FmtMoney(avail))
            If typ = "WithdrawCapital" Then
                Set pt = Partner_Totals(NzStr(rec("PartnerID")), d)
                If amt > pt("Capital") + 0.001 Then Err.Raise vbObjectError + 3307, , TF("ptn.err.capital", FmtMoney(pt("Capital")))
                Post_AddLine lines, Acc_For("PARTNER_CAPITAL"), amt, 0, "", "Partner", NzStr(rec("PartnerID"))
            Else
                Post_AddLine lines, Acc_For("PARTNER_DRAWINGS"), amt, 0, "", "Partner", NzStr(rec("PartnerID"))
            End If
            Post_AddLine lines, cashAcc, 0, amt
    End Select
    id = Data_NextID("tblPartnerTxn")
    vid = Post_Voucher(IIf(typ = "Invest", VT_RECEIPT, VT_PAYMENT), d, _
                       TF("ptn.narr", ListLabel("PartnerTxnType", typ), Partner_Name(NzStr(rec("PartnerID"))), NzStr(rec("Note"))), _
                       "Partners", id, lines)
    rec("PTxnID") = id: rec("Amount") = amt: rec("CashAccount") = cashAcc: rec("VoucherID") = vid
    Data_Add "tblPartnerTxn", rec
    Audit_Log "CREATE", "PartnerTxn", id, typ & " " & amt & " " & NzStr(rec("PartnerID"))
    Partner_Post = id
End Function

' Void = reversing voucher dated today + row voided.
Public Sub Partner_Void(ByVal ptxnID As String)
    Dim r As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3300, , T("post.err.licence")
    Set r = Data_GetRecord("tblPartnerTxn", ptxnID)
    If r Is Nothing Then Exit Sub
    If NzNum(r("IsVoid")) <> 0 Then Err.Raise vbObjectError + 3308, , T("post.err.alreadyvoid")
    Post_Reverse NzStr(r("VoucherID")), T("ptn.void")
    Data_Void "tblPartnerTxn", ptxnID
    Audit_Log "VOID", "PartnerTxn", ptxnID
End Sub

' Partner statement rows for the dashboard / report: 1-based (name, invest, capital out, capital, profit out).
Public Function Partner_Summary(ByVal asOf As Date) As Variant
    Dim lst As Variant, i As Long, r() As Variant, pt As Object
    lst = Partner_List(False)
    If IsEmpty(lst) Then Exit Function
    ReDim r(1 To UBound(lst, 1) + 1, 1 To 5)
    For i = 0 To UBound(lst, 1)
        Set pt = Partner_Totals(CStr(lst(i, 0)), asOf)
        r(i + 1, 1) = lst(i, 1): r(i + 1, 2) = pt("Invest"): r(i + 1, 3) = pt("CapitalOut")
        r(i + 1, 4) = pt("Capital"): r(i + 1, 5) = pt("ProfitOut")
    Next i
    Partner_Summary = r
End Function
