Attribute VB_Name = "modBills"
'===============================================================================
' modBills (COLONY) - units, monthly service-charge billing, special levies,
' late fee, dues. Accrual on billing (Dr 1203 receivable / Cr head income),
' settlement on receipt (Cr 1203). Never billed twice for the same
' month + unit + head. Late fee is income when collected (Cr 4108).
' BasisType: Fixed (DefaultAmount), UnitCharge (unit's MonthlyCharge),
'            PerSft (DefaultAmount x unit SizeSft).
' LateFeeType: None, Flat (value), Pct (value % of the unpaid bill).
'===============================================================================
Option Explicit

Public Function ACC_BILL_RECV() As String
    ACC_BILL_RECV = Acc_For("BILL_RECEIVABLE")
End Function

Public Function Bill_ValidMonth(ByVal billMonth As String) As Boolean
    Bill_ValidMonth = (billMonth Like "20##-##")
    If Bill_ValidMonth Then Bill_ValidMonth = (Val(Right$(billMonth, 2)) >= 1 And Val(Right$(billMonth, 2)) <= 12)
End Function

Private Function ExistingKeys(ByVal billMonth As String) As Object
    Dim a As Variant, i As Long, d As Object
    Set d = NewDict()
    a = Data_Select("tblBills", "BillMonth", billMonth)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            d(NzStr(a(i, Data_Col("tblBills", "UnitID"))) & "|" & NzStr(a(i, Data_Col("tblBills", "HeadID")))) = 1
        Next i
    End If
    Set ExistingKeys = d
End Function

' Bills every active unit with an owner for the given heads. headIDs: Collection of HeadID;
' Nothing = all active recurring heads. amountOverride > 0 = same amount for every unit (levy).
' Returns the number of bills created (0 when everything was already billed).
Public Function Bill_Generate(ByVal billMonth As String, ByVal billDate As Date, Optional ByVal headIDs As Collection = Nothing, _
                              Optional ByVal amountOverride As Double = 0, Optional ByVal unitIDs As Collection = Nothing) As Long
    Dim heads As Variant, units As Variant, i As Long, j As Long, have As Object, recs As New Collection, d As Object
    Dim amt As Double, y As Long, m As Long, dueDay As Long, incomeTot As Object, lines As Collection, k As Variant
    Dim useHead As Object, useUnit As Object, memberID As String, key As String, vid As String, id As Variant
    Dim cU As Long, cO As Long, cA As Long, cC As Long, cS As Long, cH As Long
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2700, , T("post.err.licence")
    If SocietyType() <> "COLONY" Then Err.Raise vbObjectError + 2701, , T("bill.err.colonyonly")
    If Not Bill_ValidMonth(billMonth) Then Err.Raise vbObjectError + 2702, , T("bill.err.month")
    y = CLng(Left$(billMonth, 4)): m = CLng(Right$(billMonth, 2))
    heads = Data_GetAll("tblBillHeads")
    units = Data_GetAll("tblUnits")
    If IsEmpty(heads) Or IsEmpty(units) Then Exit Function
    Set useHead = Nothing
    If Not headIDs Is Nothing Then
        Set useHead = NewDict()
        For Each id In headIDs: useHead(CStr(id)) = 1: Next id
    End If
    If Not unitIDs Is Nothing Then
        Set useUnit = NewDict()
        For Each id In unitIDs: useUnit(CStr(id)) = 1: Next id
    End If
    Set have = ExistingKeys(billMonth)
    Set incomeTot = NewDict()
    Set lines = Post_NewLines()
    cU = 1: cO = Data_Col("tblUnits", "OwnerMemberID"): cA = Data_Col("tblUnits", "IsActive")
    cC = Data_Col("tblUnits", "MonthlyCharge"): cS = Data_Col("tblUnits", "SizeSft")
    For i = 1 To UBound(heads, 1)
        cH = 1
        If NzNum(heads(i, Data_Col("tblBillHeads", "IsActive"))) <> 0 And NzNum(heads(i, Data_Col("tblBillHeads", "IsVoid"))) = 0 Then
            If useHead Is Nothing Then
                If NzNum(heads(i, Data_Col("tblBillHeads", "Recurring"))) = 0 Then GoTo NextHead
            ElseIf Not useHead.Exists(NzStr(heads(i, cH))) Then
                GoTo NextHead
            End If
            dueDay = CLng(NzNum(heads(i, Data_Col("tblBillHeads", "DueDay"))))
            If dueDay < 1 Or dueDay > 28 Then dueDay = 10
            For j = 1 To UBound(units, 1)
                memberID = NzStr(units(j, cO))
                If NzNum(units(j, cA)) <> 0 And NzNum(units(j, Data_Col("tblUnits", "IsVoid"))) = 0 And LenB(memberID) > 0 Then
                    If Not useUnit Is Nothing Then
                        If Not useUnit.Exists(NzStr(units(j, cU))) Then GoTo NextUnit
                    End If
                    key = NzStr(units(j, cU)) & "|" & NzStr(heads(i, cH))
                    If have.Exists(key) Then GoTo NextUnit
                    If amountOverride > 0 Then
                        amt = amountOverride
                    Else
                        Select Case NzStr(heads(i, Data_Col("tblBillHeads", "BasisType")))
                            Case "UnitCharge": amt = NzNum(units(j, cC))
                            Case "PerSft": amt = NzNum(heads(i, Data_Col("tblBillHeads", "DefaultAmount"))) * NzNum(units(j, cS))
                            Case Else: amt = NzNum(heads(i, Data_Col("tblBillHeads", "DefaultAmount")))
                        End Select
                    End If
                    amt = RoundTaka(amt)
                    If amt > 0 Then
                        Set d = NewDict()
                        d("BillID") = Data_NextID("tblBills")
                        d("BillNo") = Seq_Next("DOC.BillNo"): d("BillMonth") = billMonth
                        d("UnitID") = NzStr(units(j, cU)): d("MemberID") = memberID: d("HeadID") = NzStr(heads(i, cH))
                        d("Amount") = amt: d("DueDate") = DateSerial(y, m, dueDay): d("PaidAmount") = 0
                        d("LateFee") = 0: d("Status") = "Unpaid"
                        recs.Add d
                        have(key) = 1
                        Post_AddLine lines, ACC_BILL_RECV, amt, 0, memberID, "Bill", d("BillID")
                        k = NzStr(heads(i, Data_Col("tblBillHeads", "IncomeAccountCode")))
                        incomeTot(k) = NzNum(incomeTot(k)) + amt
                    End If
                End If
NextUnit:
            Next j
        End If
NextHead:
    Next i
    If recs.Count = 0 Then Exit Function
    For Each k In incomeTot.Keys
        Post_AddLine lines, CStr(k), 0, incomeTot(k)
    Next k
    vid = Post_Voucher(VT_JOURNAL, billDate, TF("bill.narr.generate", billMonth, recs.Count), "Bills", billMonth, lines)
    For Each d In recs: d("VoucherID") = vid: Next d
    Data_AddMany "tblBills", recs
    Audit_Log "CREATE", "Bills", billMonth, recs.Count & " bills, voucher " & vid
    Bill_Generate = recs.Count
End Function

Public Function Bill_Outstanding(ByVal billID As String) As Double
    Dim b As Object
    Set b = Data_GetRecord("tblBills", billID)
    If b Is Nothing Then Exit Function
    If NzNum(b("IsVoid")) <> 0 Then Exit Function
    Bill_Outstanding = RoundHalfUp(NzNum(b("Amount")) - NzNum(b("PaidAmount")), 2)
End Function

' What the member must pay today to clear the bill: unpaid amount plus any late fee now due
' (Bill_PlanPayment takes the late fee first, so the screen must offer both).
Public Function Bill_DueWithFee(ByVal billID As String, ByVal asOf As Date) As Double
    Dim b As Object
    Set b = Data_GetRecord("tblBills", billID)
    If b Is Nothing Then Exit Function
    If NzNum(b("IsVoid")) <> 0 Then Exit Function
    Bill_DueWithFee = RoundHalfUp(NzNum(b("Amount")) - NzNum(b("PaidAmount")) + LateFeeDue(b, asOf), 2)
End Function

Private Function LateFeeDue(ByVal b As Object, ByVal payDate As Date) As Double
    Dim h As Object, unpaid As Double
    If CDbl(payDate) <= NzNum(b("DueDate")) Then Exit Function
    If NzNum(b("LateFee")) > 0 Then Exit Function                  ' charged once per bill
    Set h = Data_GetRecord("tblBillHeads", NzStr(b("HeadID")))
    If h Is Nothing Then Exit Function
    unpaid = NzNum(b("Amount")) - NzNum(b("PaidAmount"))
    If unpaid <= 0 Then Exit Function
    Select Case NzStr(h("LateFeeType"))
        Case "Flat": LateFeeDue = RoundTaka(NzNum(h("LateFeeValue")))
        Case "Pct": LateFeeDue = RoundTaka(unpaid * NzNum(h("LateFeeValue")) / 100#)
    End Select
End Function

' Returns Dictionary: BillID, LateFee, Receivable, Error. Late fee is taken first.
Public Function Bill_PlanPayment(ByVal billID As String, ByVal amount As Double, ByVal payDate As Date) As Object
    Dim res As Object, b As Object, fee As Double, outS As Double
    Set res = NewDict()
    res("BillID") = billID: res("LateFee") = 0#: res("Receivable") = 0#: res("Error") = ""
    Set b = Data_GetRecord("tblBills", billID)
    If b Is Nothing Then res("Error") = T("bill.err.notfound"): Set Bill_PlanPayment = res: Exit Function
    If NzNum(b("IsVoid")) <> 0 Then res("Error") = T("bill.err.notfound"): Set Bill_PlanPayment = res: Exit Function
    outS = Bill_Outstanding(billID)
    fee = LateFeeDue(b, payDate)
    If amount > outS + fee + 0.001 Then res("Error") = TF("bill.err.overpay", FmtMoney(outS + fee)): Set Bill_PlanPayment = res: Exit Function
    If fee > amount Then fee = amount
    res("LateFee") = fee
    res("Receivable") = RoundHalfUp(amount - fee, 2)
    Set Bill_PlanPayment = res
End Function

' Recomputes PaidAmount, LateFee and Status of a bill from its non-void receipt lines.
Public Sub Bill_Recalc(ByVal billID As String)
    Dim a As Variant, i As Long, paid As Double, fee As Double, b As Object, d As Object
    Set b = Data_GetRecord("tblBills", billID)
    If b Is Nothing Then Exit Sub
    a = Data_Select("tblReceiptLines", "RefID", billID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Select Case NzStr(a(i, Data_Col("tblReceiptLines", "LineType")))
                Case "Bill": paid = paid + NzNum(a(i, Data_Col("tblReceiptLines", "Amount")))
                Case "LateFee": fee = fee + NzNum(a(i, Data_Col("tblReceiptLines", "Amount")))
            End Select
        Next i
    End If
    Set d = NewDict()
    d("PaidAmount") = RoundHalfUp(paid, 2): d("LateFee") = RoundHalfUp(fee, 2)
    If paid >= NzNum(b("Amount")) - 0.001 Then
        d("Status") = "Paid"
    ElseIf paid > 0 Then
        d("Status") = "Partial"
    Else
        d("Status") = "Unpaid"
    End If
    Data_Update "tblBills", billID, d
End Sub

' Cancels an unpaid bill (reverses its accrual with a journal).
Public Sub Bill_Void(ByVal billID As String, ByVal reason As String)
    Dim b As Object, h As Object, lines As Collection
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2700, , T("post.err.licence")
    Set b = Data_GetRecord("tblBills", billID)
    If b Is Nothing Then Err.Raise vbObjectError + 2703, , T("bill.err.notfound")
    If NzNum(b("PaidAmount")) > 0 Then Err.Raise vbObjectError + 2704, , T("bill.err.paid")
    If NzNum(b("IsVoid")) <> 0 Then Err.Raise vbObjectError + 2705, , T("post.err.alreadyvoid")
    Set h = Data_GetRecord("tblBillHeads", NzStr(b("HeadID")))
    Set lines = Post_NewLines()
    Post_AddLine lines, NzStr(h("IncomeAccountCode")), NzNum(b("Amount")), 0
    Post_AddLine lines, ACC_BILL_RECV, 0, NzNum(b("Amount")), NzStr(b("MemberID")), "Bill", billID
    Post_Voucher VT_JOURNAL, Date, TF("bill.narr.void", NzStr(b("BillNo")), reason), "Bills", billID, lines
    Data_Void "tblBills", billID
    Audit_Log "VOID", "Bill", billID, reason
End Sub

' Unpaid bills of a member or unit: total outstanding.
Public Function Bill_MemberDues(ByVal memberID As String) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblBills", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        Bill_MemberDues = Bill_MemberDues + NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount")))
    Next i
    Bill_MemberDues = RoundHalfUp(Bill_MemberDues, 2)
End Function

' Same, plus late fees that would be charged if paid on asOf (what clears every bill today).
Public Function Bill_MemberDuesWithFee(ByVal memberID As String, ByVal asOf As Date) As Double
    Dim a As Variant, i As Long
    a = Data_Select("tblBills", "MemberID", memberID)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, Data_Col("tblBills", "Amount"))) - NzNum(a(i, Data_Col("tblBills", "PaidAmount"))) > 0.001 Then
            Bill_MemberDuesWithFee = Bill_MemberDuesWithFee + Bill_DueWithFee(NzStr(a(i, 1)), asOf)
        End If
    Next i
    Bill_MemberDuesWithFee = RoundHalfUp(Bill_MemberDuesWithFee, 2)
End Function

'--- Units -----------------------------------------------------------------------
Public Function Unit_Save(ByVal rec As Object, Optional ByVal unitID As String = "") As String
    Dim ch As String, a As Variant, i As Long
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2700, , T("post.err.licence")
    If LenB(Trim$(NzStr(rec("UnitNo")))) = 0 Then Err.Raise vbObjectError + 2706, , T("unit.err.no")
    If LenB(NzStr(rec("OwnerMemberID"))) > 0 Then
        If Data_GetRecord("tblMembers", NzStr(rec("OwnerMemberID"))) Is Nothing Then Err.Raise vbObjectError + 2707, , T("mem.err.notfound")
    End If
    a = Data_GetAll("tblUnits")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblUnits", "UnitNo"))) = Trim$(NzStr(rec("UnitNo"))) And _
               NzStr(a(i, Data_Col("tblUnits", "BlockRoadMarket"))) = Trim$(NzStr(rec("BlockRoadMarket"))) And _
               NzStr(a(i, 1)) <> unitID And NzNum(a(i, Data_Col("tblUnits", "IsVoid"))) = 0 Then
                Err.Raise vbObjectError + 2708, , T("unit.err.dup")
            End If
        Next i
    End If
    If LenB(unitID) = 0 Then
        unitID = Data_Add("tblUnits", rec)
        Audit_Log "CREATE", "Unit", unitID, NzStr(rec("UnitNo"))
    Else
        ch = Data_Update("tblUnits", unitID, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "Unit", unitID, ch
    End If
    Unit_Save = unitID
End Function

Public Function BillHead_Save(ByVal rec As Object, Optional ByVal headID As String = "") As String
    Dim ch As String
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 2700, , T("post.err.licence")
    If LenB(Trim$(NzStr(rec("Name_bn")))) = 0 Then Err.Raise vbObjectError + 2709, , T("mem.err.name")
    If Not Acc_Exists(NzStr(rec("IncomeAccountCode"))) Then Err.Raise vbObjectError + 2710, , TF("post.err.account", rec("IncomeAccountCode"))
    If LenB(headID) = 0 Then
        headID = Data_Add("tblBillHeads", rec)
        Audit_Log "CREATE", "BillHead", headID, NzStr(rec("Name_bn"))
    Else
        ch = Data_Update("tblBillHeads", headID, rec)
        If LenB(ch) > 0 Then Audit_Log "EDIT", "BillHead", headID, ch
    End If
    BillHead_Save = headID
End Function
