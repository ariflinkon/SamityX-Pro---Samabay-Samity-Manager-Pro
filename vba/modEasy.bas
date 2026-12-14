Attribute VB_Name = "modEasy"
'===============================================================================
' modEasy (v1.11.0) - easy data entry helpers shared by the entry screens.
' "Type or pick" boxes: a drop-down that also takes typed text. Picking an item
' works as before; a new name is added to its master list on save (staff / field
' officer, area / collection route, flat-plot-shop unit), so no screen ever needs
' a master record to be set up somewhere else first.
'===============================================================================
Option Explicit

' Turns a combo (2 columns: ID, label) into a type-or-pick box.
Public Sub Easy_TypeBox(ByVal cbo As Object)
    cbo.Style = 0                ' fmStyleDropDownCombo: free typing
    cbo.MatchEntry = 2           ' fmMatchEntryNone: typing never jumps to another item
    cbo.MatchRequired = False
    cbo.Locked = False
End Sub

' Refills a type-or-pick box from App_RefList(kind) and shows the label of id.
Public Sub Easy_Fill(ByVal cbo As Object, ByVal kind As String, ByVal id As String)
    Dim items As Variant
    cbo.Clear
    items = App_RefList(kind)
    If Not IsEmpty(items) Then cbo.List = items
    cbo.Text = Easy_Label(kind, id)
End Sub

' Label shown for an ID (also for an inactive record).
Public Function Easy_Label(ByVal kind As String, ByVal id As String) As String
    Dim r As Object
    If LenB(id) = 0 Then Exit Function
    Select Case kind
        Case "area": Easy_Label = Mem_AreaName(id)
        Case "officer", "staff", "collector": Easy_Label = Staff_Name(id)
        Case "unit"
            Set r = Data_GetRecord("tblUnits", id)
            If Not r Is Nothing Then Easy_Label = Trim$(NzStr(r("UnitNo")) & " " & NzStr(r("BlockRoadMarket")))
    End Select
End Function

' ID for what the box holds: the picked item, or the typed name (found or added). "" = empty box.
Public Function Easy_Resolve(ByVal cbo As Object, ByVal kind As String) As String
    Dim s As String
    s = Easy_Clean(cbo.Text)
    If LenB(s) = 0 Then Exit Function
    If cbo.ListIndex >= 0 Then
        If Easy_Clean(NzStr(cbo.List(cbo.ListIndex, 1))) = s Then Easy_Resolve = NzStr(cbo.List(cbo.ListIndex, 0)): Exit Function
    End If
    Select Case kind
        Case "area": Easy_Resolve = Mem_AreaEnsure(s)
        Case "officer", "collector": Easy_Resolve = Staff_Ensure(s, True)
        Case "staff": Easy_Resolve = Staff_Ensure(s, False)
        Case "unit": Easy_Resolve = Unit_Ensure(s)
    End Select
End Function

' Trim, one space between words, no line breaks.
Public Function Easy_Clean(ByVal s As String) As String
    s = Trim$(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Easy_Clean = s
End Function

' Staff by typed name: an active staff of that name (Bangla or English, or "name - designation"
' as the list shows it), otherwise a new active staff row (field officer when asCollector).
Public Function Staff_Ensure(ByVal nameText As String, ByVal asCollector As Boolean) As String
    Dim a As Variant, i As Long, key As String, nm As String, rec As Object, p As Long
    nm = Easy_Clean(nameText)
    If LenB(nm) = 0 Then Exit Function
    key = LCase$(nm)
    a = Data_Select("tblStaff", "Status", "Active")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If LCase$(Easy_Clean(NzStr(a(i, Data_Col("tblStaff", "NameBn"))))) = key Or _
               LCase$(Easy_Clean(NzStr(a(i, Data_Col("tblStaff", "NameEn"))))) = key Or _
               LCase$(Easy_Clean(Staff_Name(NzStr(a(i, 1))) & " - " & NzStr(a(i, Data_Col("tblStaff", "Designation"))))) = key Then
                Staff_Ensure = NzStr(a(i, 1)): Exit Function
            End If
        Next i
    End If
    p = InStr(nm, " - ")                                  ' "name - designation" typed by hand
    Set rec = NewDict()
    If p > 1 Then
        rec("NameBn") = Trim$(Left$(nm, p - 1)): rec("Designation") = Trim$(Mid$(nm, p + 3))
    Else
        rec("NameBn") = nm: rec("Designation") = T(IIf(asCollector, "easy.officer", "easy.staff"))
    End If
    rec("IsCollector") = IIf(asCollector, 1, 0): rec("Status") = "Active": rec("JoinDate") = Date
    Staff_Ensure = Staff_Save(rec)
End Function

' Unit (flat / plot / shop) by typed "number [block / road / market]": an active unit with that
' Unit (flat / plot / shop) by typed "[Flat/Plot/Shop] number [block / road / market]": an active
' unit with that number (and block if given), otherwise a new unit. Strips leading type keyword
' when followed by a unit number while keeping "T-901 Test Block" split intact.
Public Function Unit_Ensure(ByVal unitText As String) As String
    Dim a As Variant, i As Long, nm As String, typ As String, rest As String
    Dim no As String, blk As String, p As Long, rec As Object, lbl As String, lw As String
    nm = Easy_Clean(unitText)
    If LenB(nm) = 0 Then Exit Function
    typ = "Flat": rest = nm
    p = InStr(nm, " ")
    If p > 0 Then
        lw = LCase$(Left$(nm, p - 1))
        If lw = "flat" Or lw = ChrW$(&H9AB) & ChrW$(&H9CD) & ChrW$(&H9B2) & ChrW$(&H9CD) & ChrW$(&H9AF) & ChrW$(&H9BE) & ChrW$(&H99F) Or lw = "apartment" Then
            typ = "Flat": rest = Trim$(Mid$(nm, p + 1))
        ElseIf lw = "plot" Or lw = ChrW$(&H9AA) & ChrW$(&H9CD) & ChrW$(&H9B2) & ChrW$(&H99F) Then
            typ = "Plot": rest = Trim$(Mid$(nm, p + 1))
        ElseIf lw = "shop" Or lw = ChrW$(&H9A6) & ChrW$(&H9CB) & ChrW$(&H995) & ChrW$(&H9BE) & ChrW$(&H9A8) Then
            typ = "Shop": rest = Trim$(Mid$(nm, p + 1))
        End If
        If LenB(rest) = 0 Then rest = nm
    End If
    a = Data_GetAll("tblUnits")
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzNum(a(i, Data_Col("tblUnits", "IsVoid"))) = 0 Then
                lbl = LCase$(Easy_Clean(NzStr(a(i, Data_Col("tblUnits", "UnitNo"))) & " " & NzStr(a(i, Data_Col("tblUnits", "BlockRoadMarket")))))
                If lbl = LCase$(nm) Or lbl = LCase$(rest) Or _
                   LCase$(Easy_Clean(NzStr(a(i, Data_Col("tblUnits", "UnitNo"))))) = LCase$(nm) Or _
                   LCase$(Easy_Clean(NzStr(a(i, Data_Col("tblUnits", "UnitNo"))))) = LCase$(rest) Then
                    Unit_Ensure = NzStr(a(i, 1)): Exit Function
                End If
            End If
        Next i
    End If
    p = InStr(rest, " ")
    If p > 0 Then
        no = Left$(rest, p - 1): blk = Trim$(Mid$(rest, p + 1))
    Else
        no = rest
    End If
    Set rec = NewDict()
    rec("UnitType") = typ: rec("UnitNo") = no: rec("BlockRoadMarket") = blk: rec("IsActive") = 1
    Unit_Ensure = Unit_Save(rec)
End Function

Public Sub Unit_AssignOwnerIfEmpty(ByVal unitID As String, ByVal memberID As String)
    Dim u As Object, d As Object
    If LenB(unitID) = 0 Or LenB(memberID) = 0 Then Exit Sub
    Set u = Data_GetRecord("tblUnits", unitID)
    If u Is Nothing Then Exit Sub
    If LenB(Trim$(NzStr(u("OwnerMemberID")))) > 0 Then Exit Sub
    Set d = NewDict(): d("OwnerMemberID") = memberID
    Data_Update "tblUnits", unitID, d
    Audit_Log "EDIT", "Unit", unitID, "owner " & memberID
End Sub

' Last profit rate used for a savings product (0 when none yet): the opening screen offers it.
Public Function Easy_LastRate(ByVal product As String) As Double
    Dim a As Variant, i As Long, best As Double, bestDate As Double, d As Double
    a = Data_Select("tblSavingsAcc", "Product", product)
    If IsEmpty(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        d = NzNum(a(i, Data_Col("tblSavingsAcc", "OpenDate")))
        If d >= bestDate Then bestDate = d: best = NzNum(a(i, Data_Col("tblSavingsAcc", "ProfitRatePct")))
    Next i
    Easy_LastRate = best
End Function
