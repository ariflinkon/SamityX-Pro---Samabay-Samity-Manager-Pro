Attribute VB_Name = "modApp"
'===============================================================================
' modApp (SamityX Pro) - implements the GeckoX Excel Kit hooks.
' Every product has one modApp with these App_* procedures (see docs/CONTRACT.md).
'===============================================================================
Option Explicit

Public Function SocietyType() As String
    SocietyType = UCase$(Setting_Get("SocietyType", "COLONY"))
End Function

'--- cache / security ---------------------------------------------------------------
Public Sub App_ClearCache()
    Loan_InvalidateCache
    Post_ClearCache
End Sub

' Accountant (= Manager): everything not reserved for Admin, approvals included.
' Collector (= field officer): collections, own reports, follow-up and survey notes.
' Viewer: reports only. (Role names are kept; the spec's Manager / Officer map onto them.)
Public Function App_RoleAllows(ByVal role As String, ByVal perm As String) As Boolean
    Select Case role
        Case ROLE_ACCOUNTANT: App_RoleAllows = True
        Case ROLE_COLLECTOR: App_RoleAllows = (perm = "COLLECT" Or perm = "REPORTS_OWN" Or perm = "FIELDLOG")
        Case ROLE_VIEWER: App_RoleAllows = (perm = "REPORTS" Or perm = "REPORTS_OWN")
    End Select
End Function

'--- ribbon / home --------------------------------------------------------------------
Public Function App_ActionSpec(ByVal id As String, ByRef perm As String, ByRef isWrite As Boolean, _
                               ByRef scope As String, ByRef phase As Long) As Boolean
    App_ActionSpec = True
    Select Case id
        Case "btnMemberNew":    perm = "MEMBER_EDIT": isWrite = True
        Case "btnMemberFind":   perm = "REPORTS_OWN"
        Case "btnReceiptPrint", "btnOverdue": perm = "REPORTS_OWN"        ' v1.12.0 Home shortcuts
        Case "btnShare":        perm = "SHARE": isWrite = True
        Case "btnSavings":      perm = "SAVINGS": isWrite = True
        Case "btnCollect":      perm = "COLLECT": isWrite = True
        Case "btnVoucher":      perm = "VOUCHER": isWrite = True
        Case "btnCashTransfer": perm = "VOUCHER": isWrite = True           ' v2.1.0 cash <-> bank transfer
        Case "btnCloudBackup":  perm = "SETTINGS"                         ' v2.1.0 Google Drive backup (Admin)
        Case "btnCashBook", "btnTrialBal", "btnLoanList": perm = "REPORTS"
        Case "btnLoanApply":    perm = "LOAN_APPLY": isWrite = True
        Case "btnLoanDisburse": perm = "LOAN_APPROVE": isWrite = True
        Case "btnLoanClose":    perm = "COLLECT": isWrite = True         ' v2.0.0: pay the whole loan, it closes
        Case "btnTraderSheet":  perm = "COLLECT": isWrite = True: scope = "TRADER"
        Case "btnAreas":        perm = "MASTERS": isWrite = True: scope = "TRADER"
        Case "btnUnits":        perm = "MASTERS": isWrite = True: scope = "COLONY"
        Case "btnBillGenerate": perm = "BILLING": isWrite = True: scope = "COLONY"
        Case "btnStaff":        perm = "PAYROLL": isWrite = True
        Case "btnSalary":       perm = "PAYROLL": isWrite = True
        Case "btnCommittee", "btnMeetings", "btnResolutions": perm = "MEETINGS": isWrite = True: scope = "COMMITTEE"
        Case "btnYearEnd":      perm = "YEAREND": isWrite = True
        Case "btnAccounts", "btnLoanProducts", "btnFunds", "btnHolidays", "btnPeriods": perm = "MASTERS": isWrite = True
        Case "btnBillHeads":    perm = "MASTERS": isWrite = True: scope = "COLONY"
        ' ---- v1.8.0
        Case "btnDashboard":    perm = "REPORTS_OWN"
        Case "btnApprovals":    perm = "APPROVE": isWrite = True
        Case "btnPartnerTxn", "btnPartners": perm = "PARTNERS": isWrite = True: scope = "PARTNERS"
        Case "btnFundAdjust":   perm = "LOAN_APPROVE": isWrite = True
        Case "btnCollSheet":    perm = "COLLECT"
        Case "btnBulkEntry":    perm = "COLLECT": isWrite = True
        Case "btnFollowUp", "btnSurvey": perm = "FIELDLOG": isWrite = True
        Case "btnTargets", "btnRecPeriods": perm = "MASTERS": isWrite = True
        Case "btnTransfer":     perm = "MEMBER_EDIT": isWrite = True
        Case "btnNominees":     perm = "MEMBER_EDIT": isWrite = True
        Case "btnPassbooks":    perm = "MEMBER_EDIT": isWrite = True
        Case "btnAdvance":      perm = "PAYROLL": isWrite = True
        Case "btnAccountMap":   perm = "MASTERS": isWrite = True
        Case Else: App_ActionSpec = False
    End Select
End Function

Public Function App_ScopeOK(ByVal scope As String) As Boolean
    If scope = "PARTNERS" Then App_ScopeOK = Partner_IsEnabled(): Exit Function
    If scope = "COMMITTEE" Then App_ScopeOK = Committee_On(): Exit Function
    App_ScopeOK = (LenB(scope) = 0) Or (SocietyType() = UCase$(scope))
End Function

Public Function App_GroupVisible(ByVal groupID As String) As Boolean
    Select Case groupID
        Case "grpColony": App_GroupVisible = (SocietyType() = "COLONY")
        Case "grpTrader": App_GroupVisible = (SocietyType() = "TRADER")
        Case "grpLoans": App_GroupVisible = (Setting_Get("LoanFundEnabled", "1") = "1")
        Case "grpPartners": App_GroupVisible = Partner_IsEnabled()
        Case Else: App_GroupVisible = True
    End Select
End Function

Public Function App_TileVisible(ByVal id As String) As Boolean
    Dim perm As String, isWrite As Boolean, scope As String, phase As Long
    App_TileVisible = True
    If App_ActionSpec(id, perm, isWrite, scope, phase) Then App_TileVisible = App_ScopeOK(scope)
    ' the bulk-entry tile shares the colony / trader slot: shown for the micro-credit type
    If id = "btnBulkEntry" Then App_TileVisible = (SocietyType() = "MFI")
    ' v2.0.0 fix: loan tiles / buttons are hidden when the society does not lend (they showed anyway)
    Select Case id
        Case "btnLoanApply", "btnLoanDisburse", "btnLoanClose", "btnLoanList", "btnFundAdjust"
            If Not App_GroupVisible("grpLoans") Then App_TileVisible = False
    End Select
End Function

' "id" or "id|same" (= shares the previous tile's slot; only one of them is visible)
Public Function App_HomeTiles() As Variant
    ' v2.0.0: quick links in one row, in the order the daily work happens: new member -> find member ->
    ' savings deposit -> loan application -> approval -> instalment collection -> bills / trader sheet /
    ' bulk entry (by society type) -> overdue list. Every other task is in the left menu; reports, backup
    ' and settings are big buttons at the bottom of Home.
    App_HomeTiles = Array("btnMemberNew", "btnMemberFind", "btnSavings", "btnLoanApply", "btnApprovals", _
                          "btnCollect", "btnBillGenerate", "btnTraderSheet|same", "btnBulkEntry|same", "btnOverdue")
End Function

' Colour of each kind of work (Home tiles, form headers): savings green, loans blue, instalments
' orange, overdue red, members teal, meetings purple, accounts slate. Called by name (modShell).
Public Function App_TileColor(ByVal id As String) As String
    Select Case id
        Case "btnSavings", "btnShare": App_TileColor = "16A34A"
        Case "btnLoanApply", "btnLoanDisburse", "btnLoanClose", "btnLoanList", "btnFundAdjust": App_TileColor = "2563EB"
        Case "btnCollect", "btnTraderSheet", "btnBulkEntry", "btnCollSheet", "btnBillGenerate": App_TileColor = "EA580C"
        Case "btnOverdue": App_TileColor = "DC2626"
        Case "btnMemberFind", "btnMemberNew", "btnNominees", "btnPassbooks", "btnTransfer": App_TileColor = "0D9488"
        Case "btnMeetings", "btnCommittee", "btnResolutions", "btnApprovals": App_TileColor = "7C3AED"
        Case "btnReceiptPrint": App_TileColor = "0F766E"
        Case "btnVoucher", "btnCashBook", "btnTrialBal", "btnReports", "btnYearEnd": App_TileColor = "475569"
        Case "btnCashTransfer": App_TileColor = "1E40AF"
        Case "btnCloudBackup": App_TileColor = "0284C7"
        Case "btnAllTasks": App_TileColor = "B7860B"
        ' v2.0.0: icon badges of the menu cards
        Case "btnDashboard", "btnCollSheet", "btnTargets": App_TileColor = "0284C7"
        Case "btnFollowUp", "btnSurvey": App_TileColor = "DB2777"
        Case "btnPartnerTxn", "btnPartners": App_TileColor = "7C3AED"
        Case "btnUnits", "btnAreas": App_TileColor = "0D9488"
        Case "btnStaff", "btnSalary", "btnAdvance": App_TileColor = "CA8A04"
        Case "btnAccounts", "btnLoanProducts", "btnBillHeads", "btnFunds", "btnHolidays", "btnAccountMap", _
             "btnRecPeriods", "btnPeriods": App_TileColor = "64748B"
        Case "btnSettings", "btnUsers", "btnBackup", "btnExport", "btnRestore", "btnDiagnostics": App_TileColor = "475569"
        Case "btnLicense", "btnGuide": App_TileColor = "B45309"
        Case "btnLang", "btnChangePwd", "btnLogout": App_TileColor = "1565C0"
        Case Else: App_TileColor = "6B7280"
    End Select
End Function

' Icon badge colour and icon of each product form: "RRGGBB|icon hex" (UI_StyleForm, UI_RICH). v2.0.0:
' the banner itself is dark blue for every popup; the badge keeps the colour of the work (savings green,
' loans blue, collection orange, members teal, approvals purple, accounts slate) and its icon.
Public Function App_FormStyle(ByVal formName As String) As String
    Select Case formName
        Case "frmSavings": App_FormStyle = "16A34A|1F4B0"             ' money bag
        Case "frmPrintAsk": App_FormStyle = "16A34A|1F9FE"            ' receipt
        Case "frmShare": App_FormStyle = "16A34A|1F4C8"
        Case "frmCollect": App_FormStyle = "EA580C|1F4B5"
        Case "frmBillGenerate": App_FormStyle = "EA580C|1F4C4"
        Case "frmLoanApply": App_FormStyle = "2563EB|1F4DD"
        Case "frmLoanDisburse": App_FormStyle = "2563EB|1F3E6"
        Case "frmSettle": App_FormStyle = "2563EB|1F6AA"
        Case "frmMember": App_FormStyle = "0D9488|1F464"
        Case "frmTransfer": App_FormStyle = "0D9488|1F504"
        Case "frmApprovals": App_FormStyle = "7C3AED|2705"
        Case "frmVoucher": App_FormStyle = "475569|270E"
        Case "frmCashBankTransfer": App_FormStyle = "1E40AF|1F3E7"     ' cash machine
        Case "frmCloudBackup": App_FormStyle = "0284C7|2601"          ' cloud
        Case "frmYearEnd": App_FormStyle = "475569|1F4C5"
        Case "frmSalary": App_FormStyle = "CA8A04|1F4B5"
        ' record editors (frmRecord passes the table name)
        Case "tblMeetings", "tblCommittee", "tblResolutions": App_FormStyle = "7C3AED|1F4C5"
        Case "tblNominees", "tblPassbooks", "tblFollowUp", "tblSurveyLog": App_FormStyle = "0D9488|1F465"
        Case "tblLoanProducts", "tblFunds", "tblFundAdjust": App_FormStyle = "2563EB|1F3E6"
        Case "tblPartners", "tblPartnerTxn": App_FormStyle = "7C3AED|1F4BC"
        Case "tblStaff", "tblStaffAdvance": App_FormStyle = "CA8A04|1F465"
        Case "tblUnits", "tblAreas": App_FormStyle = "0D9488|1F3E2"
        Case Else: App_FormStyle = "64748B|1F4CB"
    End Select
End Function

Public Sub App_HomeBuild(ByVal s As Worksheet)
    Dash_Build s
End Sub

' Home_Layout: places the dashboard for the window width; "top" = KPI cards above the menu,
' "bottom" = charts and the due list below it. Returns the next free y (points).
Public Function App_HomeLayout(ByVal s As Worksheet, ByVal region As String, ByVal x0 As Double, _
                               ByVal y As Double, ByVal w As Double) As Double
    App_HomeLayout = Dash_Layout(s, region, x0, y, w)
End Function

Public Sub App_DashboardRefresh()
    Fdr_AutoRun                                   ' v1.10.0: once a day, FDR cycles that ended + maturity
    If Lic_CanUse() Then Dash_Refresh
End Sub

' v2.2.0 (kit 1.7 hook): notifications under the bell in the Home header, one Note_Line each, joined with
' vbLf: field collections and other requests waiting for approval, cash / bank not reconciling, the
' Google Drive backup (status and last backup; moved here from the dashboard) and today's dues. The
' ledger figures come from the last Dash_Refresh (hidden cells AG9:AG11 of Home), so this stays quick.
Public Function App_Notifications(ByVal arg As String) As String
    If Sec_IsLoggedIn() Then App_Notifications = App_NoteLines()
End Function

' The lines themselves (also without a signed-in user, for the dev tests).
Public Function App_NoteLines() As String
    Dim out As String, s As Worksheet, n As Long, nAll As Long, st As String
    On Error Resume Next
    Set s = WS("shHome")
    n = Fa_PendingCount()
    If n > 0 Then
        If Fa_CanDecide() Then
            out = out & vbLf & Note_Line("warn", "1F4E5", TF("note.fa.title", FmtNum(n)), _
                                         TF("note.fa.admin", FmtMoney(Fa_PendingTotal(), False, 0)), "btnApprovals")
        Else
            out = out & vbLf & Note_Line("info", "1F4E5", TF("note.fa.title", FmtNum(n)), _
                                         TF("note.fa.other", FmtMoney(Fa_PendingTotal(), False, 0)), "btnApprovals")
        End If
    End If
    nAll = Wf_PendingCount() - n
    If nAll > 0 Then out = out & vbLf & Note_Line("warn", "231B", TF("note.appr.title", FmtNum(nAll)), T("note.appr.sub"), "btnApprovals")
    If Not s Is Nothing Then
        If CStr(s.Range("AG9").Value2) = "0" Then out = out & vbLf & Note_Line("err", "26A0", T("dash.recon.bad"), T("note.recon.sub"), "btnCashBook")
    End If
    If Cloud_IsEnabled() Then
        st = Setting_Get("GDriveLastStatus")
        If Not Cloud_IsConnected() Then
            out = out & vbLf & Note_Line("warn", "2601", T("cloud.notconnected"), T("note.cloud.connsub"), "btnCloudBackup")
        ElseIf Cloud_DoneToday() Then
            out = out & vbLf & Note_Line("ok", "2601", T("note.cloud.ok"), Cloud_StatusLine(), "btnCloudBackup")
        ElseIf st <> "OK" And LenB(st) > 0 Then
            out = out & vbLf & Note_Line("err", "2601", T("note.cloud.err"), Cloud_StatusLine(), "btnCloudBackup")
        Else
            out = out & vbLf & Note_Line("warn", "2601", T("note.cloud.wait"), Cloud_StatusLine(), "btnCloudBackup")
        End If
    ElseIf Act_Enabled("btnCloudBackup") Then
        out = out & vbLf & Note_Line("info", "2601", T("note.cloud.off"), T("note.cloud.offsub"), "btnCloudBackup")
    End If
    If Not s Is Nothing Then
        n = CLng(Val(s.Range("AG10").Value2))
        If n > 0 Then out = out & vbLf & Note_Line("info", "1F4C5", TF("note.due.title", FmtNum(n), _
                                         FmtMoney(Val(s.Range("AG11").Value2), False, 0)), T("note.due.sub"), "btnCollect")
    End If
    App_NoteLines = out
End Function

Public Sub App_OnLogin()
    Fdr_AutoRun
    Cloud_AutoSchedule                            ' v2.1.0: today's Google Drive backup, a little later
End Sub

' Kit 1.6 optional hook: workbook closing (before the local automatic backup).
Public Sub App_OnClose()
    Cloud_OnClose                                 ' v2.1.0: no timer left behind; today's Drive backup if still due
End Sub

Public Sub App_BuildInit()
End Sub

Public Sub App_RunAction(ByVal id As String)
    Dim d As Object
    Select Case id
        Case "btnMemberNew": UI_ShowMember ""
        Case "btnMemberFind": UI_ShowMember "", True
        Case "btnReceiptPrint": UI_ShowReports "RECEIPT"        ' reprint a receipt by its number
        Case "btnOverdue": UI_ShowReports "DUELIST"             ' overdue / due instalments list
        Case "btnShare": UI_ShowForm "frmShare"
        Case "btnSavings": UI_ShowForm "frmSavings"
        Case "btnCollect": UI_ShowForm "frmCollect"
        Case "btnVoucher": UI_ShowForm "frmVoucher"
        Case "btnCashTransfer": UI_ShowForm "frmCashBankTransfer"
        Case "btnCloudBackup": UI_ShowForm "frmCloudBackup"
        Case "btnLoanApply": UI_ShowForm "frmLoanApply"
        Case "btnLoanDisburse": UI_ShowForm "frmLoanDisburse"
        Case "btnLoanClose": UI_ShowLoanClose
        Case "btnBillGenerate": UI_ShowForm "frmBillGenerate"
        Case "btnSalary": UI_ShowForm "frmSalary"
        Case "btnYearEnd": UI_ShowForm "frmYearEnd"
        Case "btnCashBook": UI_ShowReports "CASHBOOK"
        Case "btnTrialBal": UI_ShowReports "TB"
        Case "btnLoanList": UI_ShowReports "LOANREG"
        Case "btnTraderSheet": UI_ShowReports "COLLENTRY"
        Case "btnAreas": UI_ShowRecord "tblAreas"
        Case "btnUnits": UI_ShowRecord "tblUnits"
        Case "btnStaff": UI_ShowRecord "tblStaff"
        Case "btnCommittee": UI_ShowRecord "tblCommittee"
        Case "btnMeetings": UI_ShowRecord "tblMeetings"
        Case "btnResolutions": UI_ShowRecord "tblResolutions"
        Case "btnAccounts": UI_ShowRecord "tblAccounts"
        Case "btnLoanProducts": UI_ShowRecord "tblLoanProducts"
        Case "btnBillHeads": UI_ShowRecord "tblBillHeads"
        Case "btnFunds": UI_ShowRecord "tblFunds"
        Case "btnHolidays": UI_ShowRecord "tblHolidays"
        Case "btnPeriods": UI_ShowRecord "tblPeriods"
        ' ---- v1.8.0
        Case "btnDashboard": R_Dashboard Date
        Case "btnApprovals": UI_ShowForm "frmApprovals"
        Case "btnPartnerTxn": UI_ShowRecord "tblPartnerTxn"
        Case "btnPartners": UI_ShowRecord "tblPartners"
        Case "btnFundAdjust": UI_ShowRecord "tblFundAdjust"
        Case "btnCollSheet": UI_ShowReports "COLLSHEET"
        Case "btnBulkEntry": UI_ShowReports "COLLENTRY"
        Case "btnFollowUp": UI_ShowRecord "tblFollowUp"
        Case "btnSurvey": UI_ShowRecord "tblSurveyLog"
        Case "btnTargets": UI_ShowRecord "tblTargets"
        Case "btnRecPeriods": UI_ShowRecord "tblRecoveryPeriods"
        Case "btnTransfer": UI_ShowForm "frmTransfer"
        Case "btnNominees": UI_ShowRecord "tblNominees"
        Case "btnPassbooks": UI_ShowRecord "tblPassbooks"
        Case "btnAdvance": UI_ShowRecord "tblStaffAdvance"
        Case "btnAccountMap": UI_ShowRecord "tblAccountMap"
    End Select
End Sub

' Product form launchers: modal, unloaded here; then the dashboard is refreshed and the steps the
' form queued with UI_Defer (receipt, statement, collection, print preview) run with no form open.
Public Sub UI_ShowMember(ByVal memberID As String, Optional ByVal searchFirst As Boolean = False)
    Dim f As frmMember
    Set f = New frmMember
    f.Setup memberID, searchFirst
    f.Show vbModal
    Unload f
    App_DashboardRefresh
    UI_RunDeferred
End Sub

'--- settings ------------------------------------------------------------------------
Public Function App_ValidateSettings(ByVal nv As Object, ByVal old As Object) As String
    If Val(nv("ShareFaceValue")) <= 0 Then App_ValidateSettings = T("set.err.share"): Exit Function
    If LenB(nv("ReceiptPrefix")) = 0 Or nv("ReceiptPrefix") Like "*[!A-Za-z0-9]*" Or Len(nv("ReceiptPrefix")) > 6 Then
        App_ValidateSettings = T("set.err.prefix"): Exit Function
    End If
    If nv.Exists("ExtraOffDay") And nv.Exists("WeeklyHoliday") Then
        If nv("ExtraOffDay") = nv("WeeklyHoliday") And nv("ExtraOffDay") <> "None" Then App_ValidateSettings = T("set.err.offday"): Exit Function
    End If
    If nv.Exists("AgeLimit1") And nv.Exists("AgeLimit2") And nv.Exists("AgeLimit3") Then
        If Not (Val(nv("AgeLimit1")) >= 1 And Val(nv("AgeLimit1")) < Val(nv("AgeLimit2")) And Val(nv("AgeLimit2")) < Val(nv("AgeLimit3"))) Then
            App_ValidateSettings = T("set.err.agelimits"): Exit Function
        End If
    End If
    If nv.Exists("BackDateDaysAccountant") Then
        If Val(nv("BackDateDaysAccountant")) < -1 Or Val(nv("BackDateDaysCollector")) < -1 Then App_ValidateSettings = T("set.err.number"): Exit Function
    End If
    If nv.Exists("GuarantorMin") Then                ' v1.9.0: the application records two guarantors / references
        If Val(nv("GuarantorMin")) < 0 Or Val(nv("GuarantorMin")) > Loan_MaxGuarantors() Then App_ValidateSettings = T("set.err.party02"): Exit Function
    End If
    If nv.Exists("LoanRefsRequired") Then
        If Val(nv("LoanRefsRequired")) < 0 Or Val(nv("LoanRefsRequired")) > Loan_MaxReferences() Then App_ValidateSettings = T("set.err.party02"): Exit Function
    End If
    If nv.Exists("SocietyLogo") Then
        If LenB(nv("SocietyLogo")) > 0 And Not FileExists(nv("SocietyLogo")) Then App_ValidateSettings = T("set.err.logo"): Exit Function
    End If
End Function

Public Function App_ConfirmSettings(ByVal nv As Object, ByVal old As Object) As Boolean
    App_ConfirmSettings = True
    If nv("SocietyType") <> old("SocietyType") And LenB(old("SocietyType")) > 0 And Data_Count("tblMembers") > 0 Then
        App_ConfirmSettings = UI_Confirm(T("set.warn.typechange"))
    End If
End Function

'--- restore / migration ---------------------------------------------------------------
Public Function App_IsMergeTable(ByVal tbl As String) As Boolean
    Select Case tbl
        Case "tblFunds", "tblAccounts", "tblLoanProducts", "tblBillHeads", "tblAccountMap": App_IsMergeTable = True
    End Select
End Function

' Natural keys of the merged tables (restore keeps the society's rows and adds new ones by key).
Public Function App_MergeKeyCols(ByVal tbl As String) As String
    Select Case tbl
        Case "tblAccounts": App_MergeKeyCols = "AccountCode"
        Case "tblFunds": App_MergeKeyCols = "FundCode"
        Case "tblLoanProducts", "tblBillHeads": App_MergeKeyCols = "Code"
        Case "tblAccountMap": App_MergeKeyCols = "MapKey"
    End Select
End Function

' Schema upgrades after a restore of an older file (columns are already matched by name).
Public Sub App_Migrate(ByVal fromVersion As Long)
    Select Case fromVersion
        Case 1: Mig_V2
        Case 2: Mig_V3
        Case 3: Mig_V4
        Case 4: Mig_V5
    End Select
End Sub

'--- references (combos and lookups) ---------------------------------------------------
Public Function App_RefList(ByVal kind As String) As Variant
    Select Case kind
        Case "acc": App_RefList = Acc_List("")
        Case "cashacc": App_RefList = Acc_List("CASHBANK")
        Case "incomeacc": App_RefList = Acc_List("Income")
        Case "expenseacc": App_RefList = Acc_List("Expense")
        Case "staff": App_RefList = Staff_List(False)
        Case "collector": App_RefList = Staff_List(True)
        Case "area": App_RefList = SimpleList("tblAreas", "AreaName", "IsActive")
        Case "product": App_RefList = SimpleList("tblLoanProducts", IIf(Lang_Current() = "en", "Name_en", "Name_bn"), "IsActive")
        Case "head": App_RefList = SimpleList("tblBillHeads", IIf(Lang_Current() = "en", "Name_en", "Name_bn"), "IsActive")
        Case "unit": App_RefList = SimpleList("tblUnits", "UnitNo", "IsActive", "BlockRoadMarket")
        Case "yearend": App_RefList = SimpleList("tblYearEnd", "FY", "")
        Case "meeting": App_RefList = SimpleList("tblMeetings", "MeetingNo", "", "MeetingDate")
        Case "officer": App_RefList = Staff_List(True)
        Case "partner": App_RefList = Partner_List()
        Case "member": App_RefList = MemberPickList()
        Case "committee": App_RefList = Cmt_PickList()
        Case "recperiod": App_RefList = SimpleList("tblRecoveryPeriods", "Title", "IsActive")
        Case "maprole": App_RefList = Acc_List("")
    End Select
End Function

' 0-based (ID, label) from a table: label column (+ optional second column), active only.
Public Function SimpleList(ByVal tbl As String, ByVal labelCol As String, ByVal activeCol As String, _
                           Optional ByVal extraCol As String = "") As Variant
    Dim a As Variant, i As Long, n As Long, r() As Variant, cL As Long, cA As Long, cE As Long, cV As Long
    a = Data_GetAll(tbl)
    If IsEmpty(a) Then Exit Function
    cL = Data_Col(tbl, labelCol): cV = Data_Col(tbl, "IsVoid")
    If LenB(activeCol) > 0 Then cA = Data_Col(tbl, activeCol)
    If LenB(extraCol) > 0 Then cE = Data_Col(tbl, extraCol)
    ReDim r(0 To UBound(a, 1) - 1, 0 To 1)
    For i = 1 To UBound(a, 1)
        If NzNum(a(i, cV)) = 0 And (cA = 0 Or NzNum(a(i, IIf(cA = 0, 1, cA))) <> 0) Then
            r(n, 0) = NzStr(a(i, 1))
            r(n, 1) = NzStr(a(i, cL))
            If cE > 0 Then
                If InStr(extraCol, "Date") > 0 Then
                    r(n, 1) = r(n, 1) & " (" & FmtDate(a(i, cE)) & ")"
                Else
                    r(n, 1) = r(n, 1) & " " & NzStr(a(i, cE))
                End If
            End If
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    Dim o() As Variant
    ReDim o(0 To n - 1, 0 To 1)
    For i = 0 To n - 1: o(i, 0) = r(i, 0): o(i, 1) = r(i, 1): Next i
    SimpleList = o
End Function

' Text typed by the user -> ID ("" when not found)
Public Function App_ResolveRef(ByVal kind As String, ByVal text As String) As String
    Dim r As Long, tx As String
    tx = Trim$(ToAsciiDigits(text))
    If LenB(tx) = 0 Then Exit Function
    Select Case kind
        Case "member": App_ResolveRef = Mem_Resolve(tx)
        Case "loan": r = Data_FindRow("tblLoans", "LoanNo", UCase$(tx)): If r = 0 Then r = Data_FindRow("tblLoans", "LoanNo", "LN-" & tx)
            If r > 0 Then App_ResolveRef = IdAt("tblLoans", r)
        Case "receipt": r = Data_FindRow("tblReceipts", "ReceiptNo", UCase$(tx)): If r > 0 Then App_ResolveRef = IdAt("tblReceipts", r)
        Case "voucher": r = Data_FindRow("tblVouchers", "VoucherNo", UCase$(tx)): If r > 0 Then App_ResolveRef = IdAt("tblVouchers", r)
        Case "cert": r = Data_FindRow("tblShareTxn", "CertificateNo", UCase$(tx)): If r > 0 Then App_ResolveRef = IdAt("tblShareTxn", r)
        Case "month": If Bill_ValidMonth(tx) Then App_ResolveRef = tx
    End Select
End Function

Private Function IdAt(ByVal tbl As String, ByVal r As Long) As String
    IdAt = NzStr(Data_Lo(tbl).DataBodyRange.Cells(r, 1).Value2)
End Function

' Active members for a pick list: MemberID, "0013  Name  (mobile)".
Private Function MemberPickList() As Variant
    Dim a As Variant, i As Long, r() As Variant, n As Long
    a = Data_Select("tblMembers", "Status", "Active")
    If IsEmpty(a) Then Exit Function
    ReDim r(0 To UBound(a, 1) - 1, 0 To 1)
    For i = 1 To UBound(a, 1)
        r(i - 1, 0) = NzStr(a(i, 1))
        r(i - 1, 1) = NzStr(a(i, Data_Col("tblMembers", "MemberNo"))) & "  " & NzStr(a(i, Data_Col("tblMembers", "NameBn"))) & _
            IIf(LenB(NzStr(a(i, Data_Col("tblMembers", "Mobile")))) > 0, "  (" & NzStr(a(i, Data_Col("tblMembers", "Mobile"))) & ")", "")
    Next i
    MemberPickList = r
End Function

Public Function App_RefDisplay(ByVal kind As String, ByVal id As String) As String
    Dim r As Object
    If LenB(id) = 0 Then Exit Function
    Select Case kind
        Case "member": App_RefDisplay = Mem_No(id)
        Case "loan": Set r = Data_GetRecord("tblLoans", id): If Not r Is Nothing Then App_RefDisplay = NzStr(r("LoanNo"))
        Case "officer", "staff": App_RefDisplay = Staff_Name(id)
        Case "partner": App_RefDisplay = Partner_Name(id)
        Case Else: App_RefDisplay = id
    End Select
End Function

'--- generic record editor (frmRecord) --------------------------------------------------
Public Function App_RecordSpec(ByVal tbl As String) As Variant
    Select Case tbl
        Case "tblAreas": App_RecordSpec = Array("AreaName|fld.AreaName|text|req", "Market|fld.Market|text|", _
            "CollectorStaffID|fld.Collector|ref:collector|", "CollectionDay|fld.CollectionDay|list:WeekDay|", _
            "Frequency|fld.Frequency|list:Frequency|", "IsActive|fld.IsActive|bool|")
        Case "tblUnits": App_RecordSpec = Array("UnitType|fld.UnitType|list:UnitType|req", "UnitNo|fld.UnitNo|text|req", _
            "BlockRoadMarket|fld.BlockRoadMarket|text|", "SizeSft|fld.SizeSft|num|", "OwnerMemberID|fld.OwnerMember|lookup:member|", _
            "OccupantName|fld.OccupantName|text|", "OccupantMobile|fld.OccupantMobile|text|", "MonthlyCharge|fld.MonthlyCharge|money|", _
            "IsActive|fld.IsActive|bool|")
        Case "tblStaff": App_RecordSpec = Array("NameBn|fld.NameBn|text|req", "NameEn|fld.NameEn|text|", _
            "Designation|fld.Designation|text|", "Mobile|fld.Mobile|text|", "NID|fld.NID|text|", "JoinDate|fld.JoinDate|date|", _
            "BasicSalary|fld.BasicSalary|money|", "Allowance|fld.Allowance|money|", "IsCollector|fld.IsCollector|bool|", _
            "Status|fld.Status|list:StaffStatus|")
        ' v1.12.0: the managing committee is its own register (owners / office bearers), not customer members
        Case "tblCommittee": App_RecordSpec = Array("Name_bn|fld.NameBn|text|req", "Post|fld.Post|list:CommitteePost|req", _
            "Mobile|fld.Mobile|text|", "NID|fld.NID|text|", "Address|fld.Address|text|", _
            "TermStart|fld.TermStart|date|req", "TermEnd|fld.TermEnd|date|", "IsActive|fld.IsActive|bool|")
        Case "tblMeetings": App_RecordSpec = Array("MeetingType|fld.MeetingType|list:MeetingType|req", "MeetingNo|fld.MeetingNo|text|", _
            "MeetingDate|fld.MeetingDate|date|req", "Venue|fld.Venue|text|", "Agenda|fld.Agenda|memo|", _
            "ChairMemberID|fld.Chair|ref:committee|", "Attendance|fld.Attendance|int|", "AttendeesNote|fld.Attendees|memo|", _
            "MinutesNote|fld.Minutes|memo|")
        Case "tblResolutions": App_RecordSpec = Array("ResolutionNo|fld.ResolutionNo|text|req", "MeetingID|fld.Meeting|ref:meeting|", _
            "ResDate|fld.ResDate|date|req", "Subject|fld.Subject|text|req", "ResolutionText|fld.ResolutionText|memo|")
        Case "tblLoanProducts": App_RecordSpec = Array("Code|fld.Code|text|req", "Name_bn|fld.Name_bn|text|req", "Name_en|fld.Name_en|text|", _
            "Method|fld.Method|list:LoanMethod|req", "RatePct|fld.RatePct|pct|req", "Frequency|fld.Frequency|list:Frequency|req", _
            "MaxAmount|fld.MaxAmount|money|", "MaxTenure|fld.MaxTenure|int|", "ProcessingFeePct|fld.ProcessingFeePct|pct|", _
            "PenaltyType|fld.PenaltyType|list:PenaltyType|", "PenaltyValue|fld.PenaltyValue|num|", "GraceDays|fld.GraceDays|int|", _
            "MinSavingsPct|fld.MinSavingsPct|pct|", "GuarantorsRequired|fld.GuarantorsRequired|int|", "IsActive|fld.IsActive|bool|")
        Case "tblBillHeads": App_RecordSpec = Array("Code|fld.Code|text|req", "Name_bn|fld.Name_bn|text|req", "Name_en|fld.Name_en|text|", _
            "IncomeAccountCode|fld.IncomeAccount|ref:incomeacc|req", "DefaultAmount|fld.DefaultAmount|money|", _
            "BasisType|fld.BasisType|list:BasisType|req", "Recurring|fld.Recurring|bool|", "LateFeeType|fld.LateFeeType|list:LateFeeType|", _
            "LateFeeValue|fld.LateFeeValue|num|", "DueDay|fld.DueDay|int|", "IsActive|fld.IsActive|bool|")
        Case "tblAccounts": App_RecordSpec = Array("AccountCode|fld.AccountCode|text|req", "Name_bn|fld.Name_bn|text|req", _
            "Name_en|fld.Name_en|text|", "AccType|fld.AccType|list:AccType|req", "Group|fld.Group|text|", "SubGroup|fld.SubGroup|text|", _
            "IsCashOrBank|fld.IsCashOrBank|bool|", "OpeningDr|fld.OpeningDr|money|", "OpeningCr|fld.OpeningCr|money|", _
            "IsSystem|fld.IsSystem|bool|ro", "IsActive|fld.IsActive|bool|")
        Case "tblFunds": App_RecordSpec = Array("FundCode|fld.Code|text|ro", "Name_bn|fld.Name_bn|text|req", "Percent|fld.Percent|pct|req", _
            "MinPercent|fld.MinPercent|pct|ro", "MaxPercent|fld.MaxPercent|pct|ro", "AccountCode|fld.AccountCode|ref:acc|ro", _
            "IsActive|fld.IsActive|bool|")
        Case "tblHolidays": App_RecordSpec = Array("HolidayDate|fld.HolidayDate|date|req", "Name|fld.HolidayName|text|req")
        Case "tblPeriods": App_RecordSpec = Array("PeriodKey|fld.PeriodKey|text|req", "IsLocked|fld.IsLocked|bool|", _
            "LockedBy|fld.LockedBy|text|ro", "LockedAt|fld.LockedAt|text|ro")
        ' ---- v1.8.0
        Case "tblAccountMap": App_RecordSpec = Array("MapKey|hdr.MapKey|text|ro", "AccountCode|fld.AccountCode|ref:acc|req", _
            "Note|fld.Note|text|ro")
        Case "tblPartners": App_RecordSpec = Array("Name_bn|fld.Name_bn|text|req", "Name_en|fld.Name_en|text|", _
            "Mobile|fld.Mobile|text|", "NID|fld.NID|text|", "ProfitSharePct|hdr.ProfitSharePct|pct|", "JoinDate|fld.JoinDate|date|", _
            "SortOrder|fld.SortOrder|int|", "IsActive|fld.IsActive|bool|")
        Case "tblPartnerTxn": App_RecordSpec = Array("TxnDate|fld.Date|date|req", "PartnerID|hdr.PartnerID|ref:partner|req", _
            "TxnType|fld.TxnType|list:PartnerTxnType|req", "Amount|fld.Amount|money|req", _
            "CashAccount|hdr.CashAccount|ref:cashacc|req", "Note|fld.Note|text|", "VoucherID|fld.Voucher|text|ro")
        Case "tblFundAdjust": App_RecordSpec = Array("AdjDate|hdr.AdjDate|date|req", "LoanID|fld.Loan|lookup:loan|req", _
            "Reason|hdr.Reason|list:FundAdjReason|req", "Note|fld.Note|text|", "Principal|hdr.Principal|money|ro", _
            "VoucherID|fld.Voucher|text|ro")
        Case "tblNominees": App_RecordSpec = Array("MemberID|fld.Member|lookup:member|req", "Name|fld.NomName|text|req", _
            "Relation|mem.NomineeRelation|list:Relation|", "NID|fld.NID|text|", "Mobile|fld.Mobile|text|", "DOB|mem.DOB|date|", _
            "SharePct|hdr.SharePct|pct|req")
        Case "tblPassbooks": App_RecordSpec = Array("MemberID|fld.Member|lookup:member|req", "PassbookNo|hdr.PassbookNo|text|", _
            "IssueDate|hdr.IssueDate|date|req", "Fee|hdr.Fee|money|", "ReceiptID|fld.Receipt|text|ro", "Note|fld.Note|text|")
        Case "tblStaffAdvance": App_RecordSpec = Array("AdvDate|hdr.AdvDate|date|req", "StaffID|fld.Staff|ref:staff|req", _
            "Amount|fld.Amount|money|req", "CashAccount|hdr.CashAccount|ref:cashacc|req", "Note|fld.Note|text|", _
            "VoucherID|fld.Voucher|text|ro")
        Case "tblFollowUp": App_RecordSpec = Array("FollowDate|hdr.FollowDate|date|req", "MemberID|fld.Member|lookup:member|req", _
            "LoanID|fld.Loan|lookup:loan|", "OfficerID|hdr.OfficerID|ref:officer|", "Note|fld.Note|memo|req", _
            "PromiseDate|hdr.PromiseDate|date|", "PromiseAmount|hdr.PromiseAmount|money|", "Status|fld.Status|list:FollowStatus|", _
            "DaysLate|hdr.DaysLate|int|ro", "AmountDue|hdr.AmountDue|money|ro")
        Case "tblTargets": App_RecordSpec = Array("OfficerID|hdr.OfficerID|ref:officer|req", "PeriodType|hdr.PeriodType|list:Frequency|req", _
            "FromDate|hdr.FromDate|date|req", "ToDate|hdr.ToDate|date|req", "TargetAmount|hdr.TargetAmount|money|req", _
            "TargetMembers|hdr.TargetMembers|int|", "Note|fld.Note|text|")
        Case "tblRecoveryPeriods": App_RecordSpec = Array("Title|hdr.Title|text|req", "FromDate|hdr.FromDate|date|req", _
            "ToDate|hdr.ToDate|date|req", "TargetAmount|hdr.TargetAmount|money|", "IsActive|fld.IsActive|bool|")
        Case "tblSurveyLog": App_RecordSpec = Array("SurveyDate|hdr.SurveyDate|date|req", "OfficerID|hdr.OfficerID|ref:officer|req", _
            "MemberID|fld.Member|lookup:member|", "Visited|hdr.Visited|bool|", "Finding|hdr.Finding|memo|req", "Note|fld.Note|text|")
    End Select
End Function

Public Function App_RecordListCols(ByVal tbl As String) As Variant
    Select Case tbl
        Case "tblAreas": App_RecordListCols = Array("AreaName", "Market", "CollectorStaffID", "CollectionDay")
        Case "tblUnits": App_RecordListCols = Array("UnitNo", "BlockRoadMarket", "OwnerMemberID", "MonthlyCharge")
        Case "tblStaff": App_RecordListCols = Array("NameBn", "Designation", "Mobile", "Status")
        Case "tblCommittee": App_RecordListCols = Array("Post", "Name_bn", "Mobile", "TermStart", "TermEnd")
        Case "tblMeetings": App_RecordListCols = Array("MeetingNo", "MeetingType", "MeetingDate", "Venue")
        Case "tblResolutions": App_RecordListCols = Array("ResolutionNo", "ResDate", "Subject")
        Case "tblLoanProducts": App_RecordListCols = Array("Code", "Name_bn", "Method", "RatePct")
        Case "tblBillHeads": App_RecordListCols = Array("Code", "Name_bn", "IncomeAccountCode", "DefaultAmount")
        Case "tblAccounts": App_RecordListCols = Array("AccountCode", "Name_bn", "AccType", "IsActive")
        Case "tblFunds": App_RecordListCols = Array("FundCode", "Name_bn", "Percent", "MinPercent")
        Case "tblHolidays": App_RecordListCols = Array("HolidayDate", "Name")
        Case "tblPeriods": App_RecordListCols = Array("PeriodKey", "IsLocked", "LockedBy")
        Case "tblAccountMap": App_RecordListCols = Array("MapKey", "AccountCode", "Note")
        Case "tblPartners": App_RecordListCols = Array("Name_bn", "Mobile", "ProfitSharePct", "IsActive")
        Case "tblPartnerTxn": App_RecordListCols = Array("TxnDate", "PartnerID", "TxnType", "Amount")
        Case "tblFundAdjust": App_RecordListCols = Array("AdjDate", "LoanID", "MemberID", "Principal")
        Case "tblNominees": App_RecordListCols = Array("MemberID", "Name", "Relation", "SharePct")
        Case "tblPassbooks": App_RecordListCols = Array("PassbookNo", "MemberID", "IssueDate", "Fee")
        Case "tblStaffAdvance": App_RecordListCols = Array("AdvDate", "StaffID", "Amount")
        Case "tblFollowUp": App_RecordListCols = Array("FollowDate", "MemberID", "PromiseDate", "Status")
        Case "tblTargets": App_RecordListCols = Array("OfficerID", "FromDate", "ToDate", "TargetAmount")
        Case "tblRecoveryPeriods": App_RecordListCols = Array("Title", "FromDate", "ToDate", "TargetAmount")
        Case "tblSurveyLog": App_RecordListCols = Array("SurveyDate", "OfficerID", "MemberID", "Finding")
    End Select
End Function

Public Function App_RecordDisplay(ByVal tbl As String, ByVal col As String, ByVal v As Variant) As String
    Select Case col
        Case "ChairMemberID": App_RecordDisplay = Cmt_Name(NzStr(v))          ' committee person (old files: a member)
        Case "OwnerMemberID", "MemberID": App_RecordDisplay = Mem_No(NzStr(v)) & " " & Mem_Name(NzStr(v))
        Case "CollectorStaffID", "OfficerID", "StaffID": App_RecordDisplay = Staff_Name(NzStr(v))
        Case "PartnerID": App_RecordDisplay = Partner_Name(NzStr(v))
        Case "TxnType": App_RecordDisplay = ListLabel("PartnerTxnType", NzStr(v))
        Case "LoanID": App_RecordDisplay = App_RefDisplay("loan", NzStr(v))
        Case "Relation": App_RecordDisplay = ListLabel("Relation", NzStr(v))
        Case "AccountCode": App_RecordDisplay = NzStr(v) & " - " & Acc_Name(NzStr(v))
        Case "AdjDate", "FollowDate", "PromiseDate", "FromDate", "ToDate", "SurveyDate", "AdvDate", "IssueDate", "TxnDate", "JoinDate"
            App_RecordDisplay = FmtDate(v)
        Case "Amount", "Principal", "TargetAmount", "Fee": App_RecordDisplay = FmtMoney(NzNum(v), False)
        Case "Post": App_RecordDisplay = ListLabel("CommitteePost", NzStr(v))
        Case "Status"
            If tbl = "tblFollowUp" Then App_RecordDisplay = ListLabel("FollowStatus", NzStr(v)) Else App_RecordDisplay = ListLabel("StaffStatus", NzStr(v))
        Case "MeetingType": App_RecordDisplay = ListLabel("MeetingType", NzStr(v))
        Case "Method": App_RecordDisplay = ListLabel("LoanMethod", NzStr(v))
        Case "AccType": App_RecordDisplay = ListLabel("AccType", NzStr(v))
        Case "CollectionDay": App_RecordDisplay = ListLabel("WeekDay", NzStr(v))
        Case "IsActive", "IsLocked", "Visited": App_RecordDisplay = IIf(NzNum(v) <> 0, T("btn.yes"), T("btn.no"))
        Case "TermStart", "TermEnd", "MeetingDate", "ResDate", "HolidayDate": App_RecordDisplay = FmtDate(v)
        Case "MonthlyCharge", "DefaultAmount": App_RecordDisplay = FmtMoney(NzNum(v), False)
        Case Else: App_RecordDisplay = NzStr(v)
    End Select
End Function

Public Function App_RecordDefault(ByVal tbl As String, ByVal col As String) As Variant
    Select Case col
        Case "IsActive", "Recurring": App_RecordDefault = 1
        Case "Status"
            If tbl = "tblStaff" Then App_RecordDefault = "Active"
            If tbl = "tblFollowUp" Then App_RecordDefault = "Open"
        Case "AdjDate", "FollowDate", "SurveyDate", "AdvDate", "IssueDate", "TxnDate", "FromDate": App_RecordDefault = Date
        Case "ToDate": App_RecordDefault = DateSerial(Year(Date), Month(Date) + 1, 0)
        Case "TxnType": App_RecordDefault = "Invest"
        Case "Reason": App_RecordDefault = "Death"
        Case "PeriodType": App_RecordDefault = "Monthly"
        Case "CashAccount": App_RecordDefault = Acc_For("CASH")
        Case "SharePct": App_RecordDefault = 100
        Case "Visited": App_RecordDefault = 1
        Case "Fee": If tbl = "tblPassbooks" Then App_RecordDefault = Val(Setting_Get("PassbookFee", "0"))
        Case "MeetingDate", "ResDate", "TermStart", "JoinDate", "HolidayDate": App_RecordDefault = Date
        Case "MeetingType": App_RecordDefault = "Committee"
        Case "UnitType": App_RecordDefault = "Flat"
        Case "Method": App_RecordDefault = "Flat"
        Case "Frequency": App_RecordDefault = "Monthly"
        Case "BasisType": App_RecordDefault = "Fixed"
        Case "LateFeeType", "PenaltyType": App_RecordDefault = "None"
        Case "DueDay": App_RecordDefault = 10
        Case "PeriodKey": App_RecordDefault = MonthKey(DateAdd("m", -1, Date))
    End Select
End Function

Public Function App_RecordCanVoid(ByVal tbl As String) As Boolean
    Select Case tbl
        Case "tblHolidays", "tblAreas", "tblResolutions", "tblCommittee", "tblMeetings", "tblUnits": App_RecordCanVoid = True
        Case "tblPartnerTxn", "tblFundAdjust", "tblStaffAdvance", "tblNominees", "tblPassbooks", "tblFollowUp", _
             "tblTargets", "tblRecoveryPeriods", "tblSurveyLog": App_RecordCanVoid = True
    End Select
End Function

' Money rows are voided with a reversing voucher; the rest are just marked void.
Public Sub App_RecordVoid(ByVal tbl As String, ByVal id As String)
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3200, , T("post.err.licence")
    Select Case tbl
        Case "tblPartnerTxn": Partner_Void id
        Case "tblFundAdjust": Fund_VoidAdjust id
        Case "tblStaffAdvance": Adv_Void id
        Case Else
            Data_Void tbl, id
            Audit_Log "VOID", tbl, id
    End Select
End Sub

Public Function App_RecordSave(ByVal tbl As String, ByVal id As String, ByVal rec As Object) As String
    Dim ch As String, r As Long, old As Object
    If Not Lic_CanWrite() Then Err.Raise vbObjectError + 3200, , T("post.err.licence")
    Select Case tbl
        Case "tblUnits": App_RecordSave = Unit_Save(rec, id)
        Case "tblBillHeads": App_RecordSave = BillHead_Save(rec, id)
        Case "tblStaff": App_RecordSave = Staff_Save(rec, id)
        Case "tblCommittee": App_RecordSave = Cmt_Save(rec, id)
        Case "tblMeetings": App_RecordSave = Mtg_Save(rec, id)
        Case "tblResolutions": App_RecordSave = Res_Save(rec, id)
        ' ---- v1.8.0: money rows are posted once and never edited (void instead)
        Case "tblPartnerTxn"
            If LenB(id) > 0 Then Err.Raise vbObjectError + 3210, , T("rec.err.posted")
            App_RecordSave = Partner_Post(rec)
        Case "tblFundAdjust"
            If LenB(id) > 0 Then Err.Raise vbObjectError + 3210, , T("rec.err.posted")
            App_RecordSave = Fund_DeathAdjust(NzStr(rec("LoanID")), CDate(rec("AdjDate")), NzStr(rec("Reason")), NzStr(rec("Note")))
        Case "tblStaffAdvance"
            If LenB(id) > 0 Then Err.Raise vbObjectError + 3210, , T("rec.err.posted")
            App_RecordSave = Adv_Post(rec)
        Case "tblNominees"
            If Mem_Get(NzStr(rec("MemberID"))) Is Nothing Then Err.Raise vbObjectError + 3211, , T("mem.err.notfound")
            If NzNum(rec("SharePct")) <= 0 Then Err.Raise vbObjectError + 3212, , T("mem.err.nomineepct")
            If LenB(Mem_NomineeCheck(NzStr(rec("MemberID")), id, NzNum(rec("SharePct")))) > 0 Then
                Err.Raise vbObjectError + 3213, , Mem_NomineeCheck(NzStr(rec("MemberID")), id, NzNum(rec("SharePct")))
            End If
            App_RecordSave = Data_SaveAudited(tbl, id, rec)
        Case "tblPassbooks"
            If Mem_Get(NzStr(rec("MemberID"))) Is Nothing Then Err.Raise vbObjectError + 3211, , T("mem.err.notfound")
            If LenB(NzStr(rec("PassbookNo"))) = 0 Then rec("PassbookNo") = Seq_NextAuto("DOC.PassbookNo", "PB-", 5)
            App_RecordSave = Data_SaveAudited(tbl, id, rec)
            Set old = NewDict(): old("PassbookNo") = rec("PassbookNo")
            Data_Update "tblMembers", NzStr(rec("MemberID")), old
        Case "tblFollowUp"
            Fld_FillFollowUp rec
            App_RecordSave = Data_SaveAudited(tbl, id, rec)
        Case "tblTargets", "tblRecoveryPeriods"
            If CDate(rec("ToDate")) < CDate(rec("FromDate")) Then Err.Raise vbObjectError + 3214, , T("rpt.err.dates")
            App_RecordSave = Data_SaveAudited(tbl, id, rec)
        Case "tblAccountMap"
            If Not Acc_Exists(NzStr(rec("AccountCode"))) Then Err.Raise vbObjectError + 3215, , TF("post.err.account", rec("AccountCode"))
            App_RecordSave = Data_SaveAudited(tbl, id, rec)
            Post_ClearCache
        Case "tblPeriods"
            If Not Bill_ValidMonth(NzStr(rec("PeriodKey"))) Then Err.Raise vbObjectError + 3201, , T("bill.err.month")
            Post_SetLock NzStr(rec("PeriodKey")), (NzNum(rec("IsLocked")) <> 0)
            App_RecordSave = IdAt("tblPeriods", Data_FindRow("tblPeriods", "PeriodKey", NzStr(rec("PeriodKey"))))
        Case Else
            Select Case tbl
                Case "tblAccounts"
                    r = Data_FindRow("tblAccounts", "AccountCode", NzStr(rec("AccountCode")))
                    If r > 0 Then
                        If IdAt("tblAccounts", r) <> id Then Err.Raise vbObjectError + 3202, , T("acc.err.dup")
                    End If
                    If LenB(id) > 0 Then
                        Set old = Data_GetRecord("tblAccounts", id)
                        If NzNum(old("IsSystem")) <> 0 And NzNum(rec("IsActive")) = 0 Then Err.Raise vbObjectError + 3203, , T("acc.err.system")
                        If NzNum(old("IsSystem")) <> 0 And NzStr(old("AccountCode")) <> NzStr(rec("AccountCode")) Then Err.Raise vbObjectError + 3203, , T("acc.err.system")
                    Else
                        rec("IsSystem") = 0
                    End If
                Case "tblFunds"
                    Set old = Data_GetRecord("tblFunds", id)
                    If Not old Is Nothing Then
                        If NzNum(rec("Percent")) < NzNum(old("MinPercent")) Then Err.Raise vbObjectError + 3204, , TF("ye.err.min", old("FundCode"), old("MinPercent"))
                        If NzNum(old("MaxPercent")) > 0 And NzNum(rec("Percent")) > NzNum(old("MaxPercent")) Then Err.Raise vbObjectError + 3204, , TF("ye.err.max", old("FundCode"), old("MaxPercent"))
                    End If
                Case "tblLoanProducts"
                    If NzNum(rec("RatePct")) <= 0 Then Err.Raise vbObjectError + 3205, , T("set.err.number")
            End Select
            id = Data_SaveAudited(tbl, id, rec)
            If tbl = "tblAccounts" Then Post_ClearCache
            App_RecordSave = id
    End Select
End Function

'--- reports ---------------------------------------------------------------------------
' 0-based (code, label, params). Params: D1, D2, REF:<kind>, TEXT:<kind>, STATUS:<ListName>
Public Function App_ReportCatalog() As Variant
    Dim c As New Collection, r() As Variant, i As Long, it As Variant, own As Boolean, colony As Boolean
    own = Not Sec_Can("REPORTS")                  ' collectors: their own collection reports only
    colony = (SocietyType() = "COLONY")
    AddRpt c, "DAILYCOLL", "D2", True
    AddRpt c, "COLLECTOR", "D1,D2", True
    AddRpt c, "DUELIST", "D1,D2", True
    AddRpt c, "RECEIPT", "TEXT:receipt", True
    AddRpt c, "STATEMENT", "D1,D2,TEXT:member", True
    AddRpt c, "DASH", "D2", True
    AddRpt c, "COLLSHEET", "D2,OPT:officer,OPT:area", True
    AddRpt c, "COLLENTRY", "D2,OPT:officer,OPT:area", True
    AddRpt c, "FOLLOWUP", "D2,OPT:officer,OPT:area", True
    AddRpt c, "OFFICER", "D1,D2", True
    AddRpt c, "DATECOLL", "D1,D2,OPT:officer,OPT:area", True
    AddRpt c, "MEMSUMMARY", "D2,TEXT:member", True
    If Not own Then
        AddRpt c, "MEMBERS", "STATUS:MemberStatus"
        AddRpt c, "IDCARD", "TEXT:member"
        AddRpt c, "ADMFORM", "TEXT:member"
        AddRpt c, "SHAREREG", ""
        AddRpt c, "SHARECERT", "TEXT:cert"
        AddRpt c, "SAVREG", ""
        AddRpt c, "SAVARREARS", "D2"
        AddRpt c, "MATURITY", "D1,D2"
        AddRpt c, "FDRMONTH", "D2"
        AddRpt c, "LOANREG", "STATUS:LoanStatus"
        AddRpt c, "LOANCARD", "TEXT:loan"
        AddRpt c, "AGREEMENT", "TEXT:loan"
        AddRpt c, "LOANPARTY", "D1,D2,STATUS:LoanStatus"
        AddRpt c, "SMSLIST", "D2,OPT:officer,OPT:area"
        AddRpt c, "AGEING", "D2"
        If colony Then
            AddRpt c, "BILLS2", "TEXT:month"
            AddRpt c, "BILLS4", "TEXT:month"
            AddRpt c, "BILLDUES", "D2"
            AddRpt c, "NOTICE", "TEXT:member"
            AddRpt c, "UNITLEDGER", "REF:unit"
        End If
        AddRpt c, "EXPENSE", "D1,D2"
        AddRpt c, "CASHBOOK", "D1,D2"
        AddRpt c, "BANKBOOK", "D1,D2,REF:cashacc"
        AddRpt c, "DAILY", "D2"
        AddRpt c, "LEDGER", "D1,D2,REF:acc"
        AddRpt c, "TB", "D2"
        AddRpt c, "IE", "D1,D2"
        AddRpt c, "PL", "D1,D2"
        AddRpt c, "BS", "D2"
        AddRpt c, "VOUCHER", "TEXT:voucher"
        AddRpt c, "DIST", "REF:yearend"
        AddRpt c, "DIVLIST", "REF:yearend"
        AddRpt c, "AGMPACK", "REF:yearend"
        AddRpt c, "ANNUAL", "D2"
        AddRpt c, "COMMITTEE", ""
        AddRpt c, "MEETNOTICE", "REF:meeting"
        AddRpt c, "RESOLUTIONS", "D1,D2"
        ' ---- v1.8.0
        AddRpt c, "TOPSHEET", "D2"
        AddRpt c, "RP", "D1,D2"
        AddRpt c, "MONTHLY", "D1,D2"
        AddRpt c, "GROUPSTMT", "D1,D2"
        AddRpt c, "MEMBAL", "D2,OPT:officer,OPT:area"
        AddRpt c, "LOANMON", "D1,D2"
        AddRpt c, "MEMBERSHIP", "D2"
        AddRpt c, "SAVPRODUCT", "D1,D2,STATUS:SavingsProduct"
        AddRpt c, "LOANDISB", "D1,D2,OPT:officer,OPT:area"
        AddRpt c, "LOANCOLL", "D1,D2,OPT:officer,OPT:area"
        AddRpt c, "FUNDREG", "D1,D2"
        If Partner_IsEnabled() Then AddRpt c, "PARTNERSTMT", "D1,D2,REF:partner"
        AddRpt c, "RECOVERY", ""
        AddRpt c, "SURVEY", "D1,D2,OPT:officer"
    End If
    ReDim r(0 To c.Count - 1, 0 To 2)
    For i = 1 To c.Count
        r(i - 1, 0) = c(i)(0): r(i - 1, 1) = T("rptn." & LCase$(c(i)(0))): r(i - 1, 2) = c(i)(1)
    Next i
    App_ReportCatalog = r
End Function

Private Sub AddRpt(ByVal c As Collection, ByVal code As String, ByVal params As String, Optional ByVal ownOK As Boolean = False)
    c.Add Array(code, params)
End Sub

Public Sub App_RunReport(ByVal code As String, ByVal d As Object)
    Select Case code
        Case "DAILYCOLL": R_DailyCollection d("D2")
        Case "COLLECTOR": R_CollectorCollection d("D1"), d("D2")
        Case "DUELIST": R_DueList d("D1"), d("D2")
        Case "RECEIPT": R_Receipt d("TEXT")
        Case "STATEMENT": R_MemberStatement d("TEXT"), d("D1"), d("D2")
        Case "COLLSHEET": R_CollectionSheet2 d
        Case "COLLENTRY": Coll_PrepareEntry NzStr(d("OPT_area")), d("D2"), NzStr(d("OPT_officer"))
        Case "MEMBERS": R_MemberList NzStr(d("STATUS"))
        Case "IDCARD": R_IDCard d("TEXT")
        Case "ADMFORM": R_AdmissionForm d("TEXT")
        Case "SHAREREG": R_ShareRegister
        Case "SHARECERT": R_ShareCertificate d("TEXT")
        Case "SAVREG": R_SavingsRegister
        Case "SAVARREARS": R_SavingsArrears d("D2")
        Case "MATURITY": R_MaturityList d("D1"), d("D2")
        Case "FDRMONTH": R_FdrMonth d("D2")
        Case "LOANREG": R_LoanRegister NzStr(d("STATUS"))
        Case "LOANCARD": R_LoanCard d("TEXT")
        Case "AGREEMENT": R_LoanAgreement d("TEXT")
        Case "LOANPARTY": R_LoanParties d("D1"), d("D2"), NzStr(d("STATUS"))
        Case "SMSLIST": R_SmsList d
        Case "AGEING": R_Ageing d("D2")
        Case "BILLS2": R_BillsPrint d("TEXT"), 2
        Case "BILLS4": R_BillsPrint d("TEXT"), 4
        Case "BILLDUES": R_BillDues d("D2")
        Case "NOTICE": R_DuesNotice d("TEXT")
        Case "UNITLEDGER": R_UnitLedger d("REF")
        Case "EXPENSE": R_ExpenseSummary d("D1"), d("D2")
        Case "CASHBOOK": R_CashBook d("D1"), d("D2")
        Case "BANKBOOK": R_BankBook d("REF"), d("D1"), d("D2")
        Case "DAILY": R_DailyStatement d("D2")
        Case "LEDGER": R_Ledger d("REF"), d("D1"), d("D2")
        Case "TB": R_TrialBalance d("D2")
        Case "IE": R_IncomeExpenditure d("D1"), d("D2")
        Case "PL": R_IncomeExpenditure d("D1"), d("D2"), "rptn.pl"
        Case "BS": R_BalanceSheet d("D2")
        Case "VOUCHER": R_Voucher d("TEXT")
        Case "DIST": R_ProfitDistribution d("REF")
        Case "DIVLIST": R_DividendList d("REF")
        Case "AGMPACK": UI_Info TF("rpt.agmdone", R_AGMPack(d("REF")))
        Case "ANNUAL": R_AnnualStats d("D2")
        Case "COMMITTEE": R_Committee
        Case "MEETNOTICE": R_MeetingNotice d("REF")
        Case "RESOLUTIONS": R_Resolutions d("D1"), d("D2")
        ' ---- v1.8.0
        Case "DASH": R_Dashboard d("D2")
        Case "FOLLOWUP": R_FollowUpList d
        Case "OFFICER": R_OfficerReport d("D1"), d("D2")
        Case "DATECOLL": R_DateCollection d("D1"), d("D2"), d
        Case "MEMSUMMARY": R_MemberSummary d("TEXT"), d("D2")
        Case "TOPSHEET": R_TopSheet d("D2")
        Case "RP": R_ReceiptsPayments d("D1"), d("D2")
        Case "MONTHLY": R_MonthlyStatement d("D1"), d("D2")
        Case "GROUPSTMT": R_GroupStatement d("D1"), d("D2")
        Case "MEMBAL": R_MemberBalances d
        Case "LOANMON": R_LoanMonitor d("D1"), d("D2")
        Case "MEMBERSHIP": R_Membership d("D2")
        Case "SAVPRODUCT": R_SavProduct NzStr(d("STATUS")), d("D1"), d("D2")
        Case "LOANDISB": R_LoanDisbursement d("D1"), d("D2"), d
        Case "LOANCOLL": R_LoanCollection d("D1"), d("D2"), d
        Case "FUNDREG": R_FundRegister d("D1"), d("D2")
        Case "PARTNERSTMT": R_PartnerStatement d("REF"), d("D1"), d("D2")
        Case "RECOVERY": R_RecoveryPeriods
        Case "SURVEY": R_SurveyLog d("D1"), d("D2"), d
    End Select
End Sub

'--- form helpers ------------------------------------------------------------------------
' Resolves txtMember (number / mobile) on a form, shows the member in lblMember.
Public Function Frm_FindMember(ByVal frm As Object) As String
    Dim id As String, m As Object, hits As Variant, i As Long, lst As String, k As Object
    id = Mem_Resolve(frm.Controls("txtMember").Text)
    If LenB(id) = 0 And LenB(Trim$(frm.Controls("txtMember").Text)) > 0 Then
        ' not a number / ID / mobile: search names; one hit is taken, several are listed
        hits = Mem_Search(frm.Controls("txtMember").Text)
        If Not IsEmpty(hits) Then
            If UBound(hits, 1) = 0 Then
                id = NzStr(hits(0, 0))
            Else
                For i = 0 To UBound(hits, 1)
                    If i > 14 Then lst = lst & "...": Exit For
                    lst = lst & hits(i, 1) & "   " & hits(i, 2) & "   " & hits(i, 3) & "   " & Mem_KindTag(NzStr(hits(i, 0))) & vbLf
                Next i
                UI_Info TF("mem.many", FmtNum(UBound(hits, 1) + 1)) & vbLf & vbLf & lst
                UI_SetError frm, T("mem.err.pickno")
                frm.Controls("lblMember").Caption = ""
                Exit Function
            End If
        End If
    End If
    If LenB(id) = 0 Then
        UI_SetError frm, T("mem.err.notfound")
        frm.Controls("lblMember").Caption = ""
        Exit Function
    End If
    Set m = Mem_Get(id)
    frm.Controls("lblMember").Caption = NzStr(m("MemberNo")) & " - " & NzStr(m("NameBn")) & "  (" & _
        ListLabel("MemberStatus", NzStr(m("Status"))) & ")" & vbLf & T("mem.Mobile") & ": " & NzStr(m("Mobile"))
    On Error Resume Next                               ' v2.0.0: forms with lblKind show loan / savings at once
    Set k = frm.Controls("lblKind")
    On Error GoTo 0
    If Not k Is Nothing Then k.Caption = Mem_KindText(id)
    UI_SetError frm, ""
    Frm_FindMember = id
End Function

' v2.0.0: what the member has with the society, so a borrower and a saver are told apart at a glance:
' running loans (principal still owed) and savings accounts (their total).
Public Function Mem_KindText(ByVal memberID As String) As String
    Dim nL As Long, nS As Long, outL As Double, sav As Double, tx As String
    MemHoldings memberID, nL, outL, nS, sav
    If nL > 0 Then tx = TF("mem.kind.loan", FmtNum(nL), FmtMoney(outL))
    If nS > 0 Then
        If LenB(tx) > 0 Then tx = tx & "   |   "
        tx = tx & TF("mem.kind.sav", FmtNum(nS), FmtMoney(sav))
    End If
    If LenB(tx) = 0 Then tx = T("mem.kind.none")
    Mem_KindText = tx
End Function

' Short marks for a search list: [Loan] [Savings].
Public Function Mem_KindTag(ByVal memberID As String) As String
    Dim nL As Long, nS As Long, outL As Double, sav As Double
    MemHoldings memberID, nL, outL, nS, sav
    If nL > 0 Then Mem_KindTag = T("mem.tag.loan")
    If nS > 0 Then Mem_KindTag = Trim$(Mem_KindTag & " " & T("mem.tag.sav"))
End Function

Private Sub MemHoldings(ByVal memberID As String, ByRef nL As Long, ByRef outL As Double, ByRef nS As Long, ByRef sav As Double)
    Dim a As Variant, i As Long
    a = Data_Select("tblLoans", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If NzStr(a(i, Data_Col("tblLoans", "Status"))) = "Active" Then
                nL = nL + 1: outL = outL + Loan_OutstandingPrincipal(NzStr(a(i, 1)))
            End If
        Next i
    End If
    a = Data_Select("tblSavingsAcc", "MemberID", memberID)
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            Select Case NzStr(a(i, Data_Col("tblSavingsAcc", "Status")))
                Case "Active", "Matured"
                    nS = nS + 1: sav = sav + Sav_Balance(NzStr(a(i, 1)))
            End Select
        Next i
    End If
End Sub

' v2.0.0: Loans > "Pay off and close a loan": the collection screen in pay-off mode (the whole amount
' still owed on the picked loan; the loan closes by itself when the receipt is saved).
Public Sub UI_ShowLoanClose()
    Dim f As frmCollect
    Set f = New frmCollect
    f.PayoffMode
    f.Show vbModal
    Unload f
    App_DashboardRefresh
    UI_RunDeferred
End Sub

Public Sub UI_ShowCollect(ByVal memberID As String)
    Dim f As frmCollect
    Set f = New frmCollect
    f.Preset memberID
    f.Show vbModal
    Unload f
    App_DashboardRefresh
    UI_RunDeferred
End Sub

Public Sub UI_ShowSettle(ByVal memberID As String)
    Dim f As frmSettle
    Set f = New frmSettle
    f.Setup memberID
    f.Show vbModal
    Unload f
    App_DashboardRefresh
    UI_RunDeferred
End Sub
