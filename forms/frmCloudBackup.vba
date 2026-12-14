'===============================================================================
' frmCloudBackup (v2.1.0, Admin) - backup to the society's own Google Drive (modCloudBackup).
'   1 Connect: the browser opens Google's page; sign in with the society's Gmail and allow.
'     Back here, "Check connection" saves the Gmail address and switches the daily backup on.
'   2 Status: Gmail, last backup, last result.
'   3 Daily backup on / off and how many backups to keep in Drive.
' "Backup now" uploads at once. "Disconnect" removes the permission (the Drive files stay).
'===============================================================================
Option Explicit

Private Sub UserForm_Initialize()
    UI_StyleForm Me, "rb.btnCloudBackup"
    UI_Captions Me, Array("lblHint=cloud.hint", "btnConnect=cloud.connect", "btnVerify=cloud.verify", _
        "btnDisconnect=cloud.disconnect", "chkEnabled=set.GDriveBackupEnabled", "lblKeep=set.GDriveKeepCount", _
        "btnSaveSet=btn.save", "lblLocal=cloud.local", "btnBackupNow=cloud.now")
    txtKeep.Font.Name = "Segoe UI"
    lblLocal.ForeColor = CLR_MUTED
    lblStatus.Font.Bold = True
    ShowState
End Sub

Private Sub UserForm_Activate()
    UI_SetTitle Me, T("rb.btnCloudBackup")
End Sub

Private Sub ShowState()
    Dim ok As Boolean
    ok = Cloud_IsConnected()
    lblStatus.Caption = Cloud_StatusLine() & vbLf & IIf(ok, TF("cloud.keepinfo", Setting_Get("GDriveKeepCount", "30")), T("cloud.howto"))
    lblStatus.ForeColor = IIf(ok, IIf(Cloud_DoneToday(), CLR_OK, CLR_NAVY), CLR_MUTED)
    chkEnabled.Value = Cloud_IsEnabled()
    chkEnabled.Enabled = ok
    txtKeep.Text = Setting_Get("GDriveKeepCount", "30")
    btnBackupNow.Enabled = ok
    btnDisconnect.Enabled = ok
End Sub

Private Function Allowed() As Boolean
    UI_SetError Me, ""
    Allowed = Sec_Require("SETTINGS")
End Function

Private Sub btnConnect_Click()
    On Error GoTo EH
    If Not Allowed() Then Exit Sub
    Cloud_Connect
    UI_SetOK Me, T("cloud.opened")
    btnVerify.SetFocus
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnVerify_Click()
    Dim msg As String
    On Error GoTo EH
    If Not Allowed() Then Exit Sub
    If Cloud_Verify(msg) Then UI_SetOK Me, msg Else UI_SetError Me, msg
    ShowState
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnDisconnect_Click()
    On Error GoTo EH
    If Not Allowed() Then Exit Sub
    If Not UI_Confirm(TF("cloud.confirmdisconnect", Setting_Get("GDriveEmail"))) Then Exit Sub
    Cloud_Disconnect
    ShowState
    UI_SetOK Me, T("cloud.disconnected")
    Exit Sub
EH:
    UI_SetError Me, Err.Description
End Sub

Private Sub btnSaveSet_Click()
    Dim n As Double, ok As Boolean
    If Not Allowed() Then Exit Sub
    n = ParseAmount(txtKeep.Text, ok)
    If Not ok Or n < 1 Or n > 365 Or n <> Int(n) Then UI_SetError Me, T("cloud.err.keep"): Exit Sub
    Setting_Set "GDriveKeepCount", CStr(CLng(n))
    Setting_Set "GDriveBackupEnabled", IIf(chkEnabled.Value, "1", "0")
    Audit_Log "UPDATE", "Settings", "GDrive", "enabled=" & IIf(chkEnabled.Value, "1", "0") & " keep=" & CLng(n)
    ShowState
    UI_SetOK Me, T("msg.saved")
End Sub

Private Sub btnBackupNow_Click()
    Dim fn As String
    On Error GoTo EH
    If Not Allowed() Then Exit Sub
    Application.Cursor = xlWait
    fn = Cloud_BackupNow(False)
    Application.Cursor = xlDefault
    ShowState
    UI_SetOK Me, TF("cloud.done", fn)
    Exit Sub
EH:
    Application.Cursor = xlDefault
    ShowState
    UI_SetError Me, Err.Description
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
End Sub
