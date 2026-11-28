'===============================================================================
' frmMember - admission and profile (basic, address, nominee, status), photo,
' search, and shortcuts to collection, statement and exit settlement.
' Members are never deleted; status changes only through exit settlement.
' v1.10.0: Area / market (collection route) is typed freely: any name, or one already used
' (picked from the drop-down); Mem_Save turns the text into an area (Mem_AreaEnsure).
' v1.11.0 easy entry: everything a new member needs is on the first tab (two columns): name,
' father / husband, mobile, NID, birth date, gender, admission date, address, area or unit,
' occupation, nominee, field officer. Field officer and unit are type-or-pick (a new name is
' added on save). "Paid today" (admission fee, shares, savings) is received on the same Save
' as one money receipt - no second screen. Rarely used fields are on "More details".
'===============================================================================
Option Explicit

Private mKeyID As String
Private mCtl As Object
Private mType As Object
Private mPay As Object                 ' "paid today" boxes: Adm, Share, Sav (new members only)
Private mPayLbl As Collection

Public Sub Setup(ByVal memberID As String, ByVal searchFirst As Boolean)
    Dim y1 As Double, y2 As Double, colony As Boolean, place As String, k As Variant
    UI_StyleForm Me, "frm.member"
    UI_Captions Me, Array("lblFind=frm.search", "btnFind=frm.search", "btnNew=btn.new", "btnSave=btn.save", _
        "btnCollect=rb.btnCollect", "btnStatement=rptn.statement", "btnExit=mem.exit")
    mpTabs.Pages(0).Caption = T("easy.tab.main"): mpTabs.Pages(1).Caption = T("easy.tab.more")
    mpTabs.Pages(2).Caption = T("mem.tab.status")
    Set mCtl = NewDict(): Set mType = NewDict()
    colony = (SocietyType() = "COLONY")
    place = IIf(colony, "UnitID|mem.UnitID|ref:unit|", "AreaID|easy.lbl.area|ref:area|")
    ' 1st tab: all a new member needs, two columns
    y1 = UI_BuildFields(mpTabs.Pages(0), Array("MemberNo|mem.MemberNo|text|ro", "NameBn|mem.NameBn|text|req", _
        "FatherOrHusband|mem.FatherOrHusband|text|req", "Mobile|mem.Mobile|text|req", "NID|mem.NID|text|", _
        "DOB|mem.DOB|date|", "Gender|mem.Gender|list:Gender|", "AdmissionDate|mem.AdmissionDate|date|req"), _
        mCtl, mType, 8, 6, 130, 170)
    y2 = UI_BuildFields(mpTabs.Pages(0), Array("PresentAddress|mem.PresentAddress|memo|", place, _
        "Occupation|mem.Occupation|text|", "NomineeName|mem.NomineeName|text|req", _
        "NomineeRelation|mem.NomineeRelation|list:Relation|", "OfficerID|hdr.OfficerID|ref:officer|"), _
        mCtl, mType, 324, 6, 135, 180)
    BuildPayBox IIf(y1 > y2, y1, y2) + 4
    ' 2nd tab: more details
    UI_BuildFields mpTabs.Pages(1), Array("NameEn|mem.NameEn|text|", "MotherName|mem.MotherName|text|", _
        "AltMobile|mem.AltMobile|text|", "AdmissionResolutionNo|mem.AdmissionResolutionNo|text|", _
        "District|hdr.District|text|", "Upazila|hdr.Upazila|text|", "MemberType|hdr.MemberType|list:MemberType|"), _
        mCtl, mType, 8, 8, 150, 230
    If colony Then
        UI_BuildFields mpTabs.Pages(1), Array("PermanentAddress|mem.PermanentAddress|memo|", "NomineeNID|mem.NomineeNID|text|", _
            "NomineeSharePct|mem.NomineeSharePct|pct|", "RefMemberID|hdr.RefMemberID|lookup:member|", _
            "RefStaffID|hdr.RefStaffID|ref:officer|"), mCtl, mType, 400, 8, 150, 230
    Else
        UI_BuildFields mpTabs.Pages(1), Array("PermanentAddress|mem.PermanentAddress|memo|", "BusinessName|mem.BusinessName|text|", _
            "NomineeNID|mem.NomineeNID|text|", "NomineeSharePct|mem.NomineeSharePct|pct|", _
            "RefMemberID|hdr.RefMemberID|lookup:member|", "RefStaffID|hdr.RefStaffID|ref:officer|"), mCtl, mType, 400, 8, 150, 230
    End If
    ' 3rd tab: status (read only) and documents
    UI_BuildFields mpTabs.Pages(2), Array("Status|mem.Status|text|ro", "StatusDate|mem.StatusDate|date|ro", _
        "StatusNote|mem.StatusNote|memo|ro", "PassbookNo|hdr.PassbookNo|text|ro", "SignaturePath|hdr.SignaturePath|text|", _
        "NIDImagePath|hdr.NIDImagePath|text|", "ApprovedBy|hdr.ApprovedBy|text|ro"), mCtl, mType, 8, 8, 170, 400
    ' type-or-pick boxes: nothing has to be set up elsewhere first
    For Each k In Array("AreaID", "UnitID", "OfficerID", "RefStaffID")
        If mCtl.Exists(k) Then Easy_TypeBox mCtl(k): mType(k) = "text|"
    Next k
    btnPhoto.Caption = T("mem.photo")
    imgPhoto.ZOrder 0: btnPhoto.ZOrder 0
    lstFind.ColumnCount = 5
    lstFind.ColumnWidths = "0 pt;80 pt;430 pt;150 pt;120 pt"
    txtFind.Font.Name = "Segoe UI"
    mpTabs.Value = 0
    If LenB(memberID) > 0 Then
        LoadMember memberID
    Else
        ClearFields
    End If
    If searchFirst Then LoadSearch ""
End Sub

' "Paid today" row on the first tab (new member only): admission fee, number of shares, savings.
Private Sub BuildPayBox(ByVal y As Double)
    Dim lbl As Object, tb As Object, i As Long, keys As Variant, caps As Variant
    Set mPay = NewDict(): Set mPayLbl = New Collection
    Set lbl = mpTabs.Pages(0).Controls.Add("Forms.Label.1", "lblPayHead", True)
    lbl.Left = 8: lbl.Top = y: lbl.Width = 620: lbl.Height = 22
    lbl.Caption = T("easy.payhead"): lbl.Font.Name = UI_Font(): lbl.Font.Size = UI_FontSize() - 1: lbl.Font.Bold = True
    mPayLbl.Add lbl
    keys = Array("Adm", "Share", "Sav")
    caps = Array("easy.payadm", "easy.payshare", "easy.paysav")
    For i = 0 To 2
        Set lbl = mpTabs.Pages(0).Controls.Add("Forms.Label.1", "lblPay" & keys(i), True)
        lbl.Left = 8 + i * 210: lbl.Top = y + 28: lbl.Width = 88: lbl.Height = 24   ' v2.0.0: label left of its box
        lbl.Caption = T(caps(i)): lbl.Font.Name = UI_Font(): lbl.Font.Size = UI_FontSize() - 1
        mPayLbl.Add lbl
        Set tb = mpTabs.Pages(0).Controls.Add("Forms.TextBox.1", "txtPay" & keys(i), True)
        tb.Left = 98 + i * 210: tb.Top = y + 25: tb.Width = 104: tb.Height = 26
        tb.Font.Name = "Segoe UI": tb.Font.Size = 11
        Set mPay(keys(i)) = tb
    Next i
End Sub

Private Sub ShowPayBox(ByVal on_ As Boolean)
    Dim c As Variant, k As Variant
    If mPay Is Nothing Then Exit Sub
    For Each c In mPayLbl: c.Visible = on_: Next c
    For Each k In mPay.Keys: mPay(k).Visible = on_: Next k
    If on_ Then
        mPay("Adm").Text = FmtMoney(Val(Setting_Get("AdmissionFee", "0")), False)
        mPay("Share").Text = "": mPay("Sav").Text = ""
    End If
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("frm.member")
End Sub

' Type-or-pick box: refill its list (names added since the form opened are offered too) and show id.
Private Sub WriteBox(ByVal k As String, ByVal id As String)
    If Not mCtl.Exists(k) Then Exit Sub
    Easy_Fill mCtl(k), BoxKind(k), id
End Sub

Private Function BoxKind(ByVal k As String) As String
    Select Case k
        Case "AreaID": BoxKind = "area"
        Case "UnitID": BoxKind = "unit"
        Case Else: BoxKind = "officer"
    End Select
End Function

Private Sub ClearFields()
    Dim k As Variant
    mKeyID = ""
    For Each k In mCtl.Keys
        Select Case k
            Case "AreaID", "UnitID", "OfficerID", "RefStaffID": WriteBox CStr(k), ""
            Case "AdmissionDate": UI_WriteField mCtl(k), mType(k), Date
            Case "NomineeSharePct": UI_WriteField mCtl(k), mType(k), 100
            Case "Gender": UI_WriteField mCtl(k), mType(k), "M"
            Case "MemberType": UI_WriteField mCtl(k), mType(k), "General"
            Case Else: UI_WriteField mCtl(k), mType(k), Empty
        End Select
    Next k
    ShowPhoto ""
    ShowPayBox True
    btnCollect.Enabled = False: btnStatement.Enabled = False: btnExit.Enabled = False
    UI_SetError Me, ""
End Sub

Private Sub LoadMember(ByVal id As String)
    Dim m As Object, k As Variant
    Set m = Mem_Get(id)
    If m Is Nothing Then Exit Sub
    mKeyID = id
    For Each k In mCtl.Keys
        If k = "Status" Then
            mCtl(k).Text = ListLabel("MemberStatus", NzStr(m("Status")))
        ElseIf k = "AreaID" Or k = "UnitID" Or k = "OfficerID" Or k = "RefStaffID" Then
            WriteBox CStr(k), NzStr(m(k))
        Else
            UI_WriteField mCtl(k), mType(k), m(k)
        End If
    Next k
    ShowPhoto NzStr(m("PhotoPath"))
    ShowPayBox False
    btnCollect.Enabled = (NzStr(m("Status")) = "Active")
    btnStatement.Enabled = True
    btnExit.Enabled = (NzStr(m("Status")) = "Active")
    UI_SetOK Me, TF("mem.summary", Shr_Qty(id), FmtMoney(Sav_MemberTotal(id)), FmtMoney(Loan_MemberOutstanding(id)))
End Sub

Private Sub ShowPhoto(ByVal path As String)
    On Error Resume Next
    Set imgPhoto.Picture = Nothing
    If FileExists(path) Then Set imgPhoto.Picture = LoadPicture(path)
    imgPhoto.Tag = path
End Sub

Private Sub LoadSearch(ByVal text As String)
    UI_FillList lstFind, Mem_Search(text), "0 pt;80 pt;430 pt;150 pt;120 pt"
End Sub

Private Sub btnFind_Click()
    LoadSearch txtFind.Text
End Sub

Private Sub txtFind_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then LoadSearch txtFind.Text: KeyCode = 0
End Sub

Private Sub lstFind_Click()
    If lstFind.ListIndex >= 0 Then LoadMember NzStr(lstFind.List(lstFind.ListIndex, 0))
End Sub

Private Sub btnNew_Click()
    ClearFields
    mpTabs.Value = 0
End Sub

Private Sub btnSave_Click()
    Dim rec As Object, k As Variant, v As Variant, e As String, id As String, isNew As Boolean, areaText As String
    Dim payAdm As Double, payShare As Double, paySav As Double
    On Error GoTo EH
    UI_SetError Me, ""
    If Not Lic_RequireWrite() Then Exit Sub
    If Not Sec_Require("MEMBER_EDIT") Then Exit Sub
    Set rec = NewDict()
    For Each k In mCtl.Keys
        If InStr(mType(k), "|ro") = 0 Then
            If Not UI_ReadField(mCtl(k), mType(k), v, e) Then
                UI_SetError Me, IIf(Lang_Has("mem." & k), T("mem." & k), T("hdr." & k)) & ": " & T(e)
                mpTabs.Value = mCtl(k).Parent.Index
                Exit Sub
            End If
            rec(k) = v
        End If
    Next k
    rec("PhotoPath") = NzStr(imgPhoto.Tag)
    isNew = (LenB(mKeyID) = 0)
    If isNew Then
        If Not ReadPay(payAdm, payShare, paySav) Then Exit Sub
    End If
    For Each k In Array("UnitID", "OfficerID", "RefStaffID")       ' typed name -> found or added
        If rec.Exists(k) Then rec(k) = Easy_Resolve(mCtl(k), BoxKind(CStr(k)))
    Next k
    If rec.Exists("AreaID") Then                    ' typed area / market / route -> area row on save
        areaText = NzStr(rec("AreaID")): rec.Remove "AreaID"
        id = Mem_Save(rec, mKeyID, areaText)
    Else
        id = Mem_Save(rec, mKeyID)
    End If
    If rec.Exists("UnitID") Then Unit_AssignOwnerIfEmpty NzStr(rec("UnitID")), id
    LoadMember id
    LoadSearch txtFind.Text
    If isNew Then
        If payAdm + payShare + paySav > 0 Then
            TakePayment id, payAdm, payShare, paySav
        ElseIf UI_Confirm(TF("mem.created", Mem_No(id))) Then
            Me.Hide                                 ' collection (and its receipt) opens after this form closes
            UI_Defer "UI_ShowCollect", id
        End If
    Else
        UI_SetOK Me, T("msg.saved")
    End If
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

' Reads "paid today": admission fee, number of shares (whole), savings. False = bad number.
Private Function ReadPay(ByRef adm As Double, ByRef shares As Double, ByRef sav As Double) As Boolean
    Dim ok As Boolean
    If mPay Is Nothing Then ReadPay = True: Exit Function
    adm = ParseAmount(mPay("Adm").Text, ok)
    If Not ok Or adm < 0 Then UI_SetError Me, T("easy.payadm") & ": " & T("set.err.number"): mpTabs.Value = 0: Exit Function
    shares = ParseAmount(mPay("Share").Text, ok)
    If Not ok Or shares < 0 Or shares <> Int(shares) Then UI_SetError Me, T("shr.err.qty"): mpTabs.Value = 0: Exit Function
    sav = ParseAmount(mPay("Sav").Text, ok)
    If Not ok Or sav < 0 Then UI_SetError Me, T("easy.paysav") & ": " & T("set.err.number"): mpTabs.Value = 0: Exit Function
    ReadPay = True
End Function

' One money receipt for what the new member paid today (admission fee + shares + compulsory
' savings). A member waiting for approval pays after approval (collection screen).
Private Sub TakePayment(ByVal id As String, ByVal adm As Double, ByVal shares As Double, ByVal sav As Double)
    Dim lines As New Collection, hdr As Object, sid As String, rid As String, total As Double
    On Error GoTo EH
    If Not Mem_IsActive(id) Then UI_SetOK Me, TF("easy.paylater", Mem_No(id)): Exit Sub
    If adm > 0 Then lines.Add Rcpt_NewLine("AdmissionFee", adm, id)
    If shares > 0 Then lines.Add Rcpt_NewLine("Share", shares * Shr_FaceValue(), id, CLng(shares))
    If sav > 0 Then
        sid = Sav_FindAccount(id, "Compulsory")
        If LenB(sid) = 0 Then sid = Sav_FindAccount(id, "Voluntary")
        If LenB(sid) = 0 Then sid = Sav_Open(id, "Voluntary", 0, 0, 0, Date)
        lines.Add Rcpt_NewLine("Savings", sav, sid)
    End If
    total = adm + shares * Shr_FaceValue() + sav
    If Not UI_Confirm(TF("easy.payconfirm", Mem_No(id), FmtMoney(total))) Then
        UI_SetOK Me, TF("easy.paylater", Mem_No(id)): Exit Sub
    End If
    Set hdr = NewDict()
    hdr("ReceiptDate") = Date: hdr("MemberID") = id: hdr("PayMode") = "Cash"
    hdr("CashBankAccount") = Acc_For("CASH"): hdr("Note") = T("easy.paynote")
    rid = Rcpt_Post(hdr, lines)
    Me.Hide
    UI_Defer "R_Receipt", rid
    UI_Defer "UI_AskPreview", "rptReceipt", "col.printnow"
    Exit Sub
EH:
    UI_SetError Me, TF("easy.payfailed", Mem_No(id)) & " " & Err.Description
End Sub

' Collection, statement and settlement open after this form is closed (UI_Defer), so their
' receipt / statement sheet and print preview are never blocked by a form left open underneath.
Private Sub btnCollect_Click()
    If LenB(mKeyID) = 0 Then Exit Sub
    Me.Hide
    UI_Defer "UI_ShowCollect", mKeyID
End Sub

Private Sub btnStatement_Click()
    If LenB(mKeyID) = 0 Then Exit Sub
    Me.Hide
    UI_Defer "R_MemberStatement", mKeyID, FYStart(Date), Date
End Sub

Private Sub btnExit_Click()
    If LenB(mKeyID) = 0 Then Exit Sub
    Me.Hide
    UI_Defer "UI_ShowSettle", mKeyID
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub

Private Sub mpTabs_Change()
    imgPhoto.Visible = (mpTabs.Value = 0)
    btnPhoto.Visible = imgPhoto.Visible
End Sub

Private Sub btnPhoto_Click()
    Dim f As Variant, dest As String, folder As String
    f = Application.GetOpenFilename("Images (*.jpg;*.jpeg;*.bmp;*.gif),*.jpg;*.jpeg;*.bmp;*.gif")
    If VarType(f) = vbBoolean Then Exit Sub
    folder = ThisWorkbook.Path & "\Photos"
    If Not FolderExists(folder) Then MkDir folder
    dest = folder & "\" & IIf(LenB(mKeyID) > 0, mKeyID, "new_" & Format$(Now, "yyyymmddhhnnss")) & LCase$(Mid$(f, InStrRev(f, ".")))
    FileCopy f, dest
    ShowPhoto dest
End Sub
