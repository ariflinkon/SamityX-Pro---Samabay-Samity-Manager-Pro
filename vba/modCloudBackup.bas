Attribute VB_Name = "modCloudBackup"
'===============================================================================
' modCloudBackup (v2.1.0) - daily backup of the workbook to the society's own Google Drive.
' No Google secret is in this file. The GeckoX licence server is only the OAuth broker: it keeps
' the society's Drive permission (refresh token, encrypted) and hands this PC a short-lived access
' token for each backup. The backup file itself goes straight from this PC to Google Drive (it
' never passes through the licence server).
'   Connect   Lic_DeviceCall gdrive_init (device-signed, like the licence check) -> connect_url ->
'             the browser shows Google's consent page (scope drive.file: the program only sees the
'             files it made) -> "Verify" asks gdrive_token with the poll code -> email saved.
'   Backup    Data_FlushProtect, SaveCopyAs into %TEMP%\SamityXPro_Backup_<yyyy-mm-dd_hhnn>.xlsm,
'             access token, folder "SamityX Pro Backups" (made once, id in GDriveFolderId), upload
'             (multipart up to 5 MB, resumable above), temp file deleted, the oldest backups past
'             GDriveKeepCount deleted from the folder, GDriveLastBackupAt / GDriveLastStatus set.
'   Daily     after login (20 s later, so the sign-in is not held up) and, if that did not happen,
'             when the workbook closes: once a day while GDriveBackupEnabled = 1. No internet or the
'             server / Google cannot be reached: the reason goes to GDriveLastStatus and the next
'             start tries again. The user is never stopped and no message pops up.
'   Disconnect  gdrive_disconnect (the server also revokes the permission at Google).
'===============================================================================
Option Explicit

Private Const DRIVE_FILES As String = "https://www.googleapis.com/drive/v3/files"
Private Const DRIVE_UPLOAD As String = "https://www.googleapis.com/upload/drive/v3/files"
Private Const FOLDER_NAME As String = "SamityX Pro Backups"
Private Const FILE_PREFIX As String = "SamityXPro_Backup_"
Private Const XLSM_MIME As String = "application/vnd.ms-excel.sheet.macroEnabled.12"
Private Const FOLDER_MIME As String = "application/vnd.google-apps.folder"
Private Const MULTIPART_MAX As Long = 5000000        ' Google: multipart for 5 MB or less
Private Const AUTO_DELAY_SEC As Long = 20

Private mPollCode As String       ' from gdrive_init, sent with the Verify call
Private mTried As Boolean         ' the automatic backup ran (or failed) in this session
Private mTimerAt As Date          ' pending Application.OnTime (0 = none)

'--- status ---------------------------------------------------------------------
Public Function Cloud_IsConnected() As Boolean
    Cloud_IsConnected = (LenB(Setting_Get("GDriveEmail")) > 0)
End Function

Public Function Cloud_IsEnabled() As Boolean
    Cloud_IsEnabled = (Setting_Get("GDriveBackupEnabled", "0") = "1")
End Function

' Today's backup is in Google Drive.
Public Function Cloud_DoneToday() As Boolean
    Cloud_DoneToday = (Left$(Setting_Get("GDriveLastBackupAt"), 10) = Format$(Date, "yyyy-mm-dd"))
End Function

' One line for Home and the backup screen.
Public Function Cloud_StatusLine() As String
    Dim lastAt As String, st As String
    If Not Cloud_IsConnected() Then Cloud_StatusLine = T("cloud.notconnected"): Exit Function
    lastAt = Setting_Get("GDriveLastBackupAt")
    If LenB(lastAt) = 0 Then lastAt = T("cloud.never") Else lastAt = FmtDateTime(IsoToDate(lastAt))
    st = Setting_Get("GDriveLastStatus")
    If st = "OK" Or LenB(st) = 0 Then
        Cloud_StatusLine = TF("cloud.line", Setting_Get("GDriveEmail"), lastAt)
    Else
        Cloud_StatusLine = TF("cloud.lineerr", Setting_Get("GDriveEmail"), lastAt, st)
    End If
End Function

Private Function IsoToDate(ByVal s As String) As Variant
    On Error GoTo Bad
    IsoToDate = DateSerial(CInt(Mid$(s, 1, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + _
                TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), 0)
    Exit Function
Bad:
    IsoToDate = s
End Function

Private Sub SetStatus(ByVal msg As String)
    Setting_Set "GDriveLastStatus", Left$(Replace(Replace(msg, vbCr, " "), vbLf, " "), 200)
End Sub

'--- licence server (broker) -------------------------------------------------------
' Device-signed call; raises with the server's message (Bangla when it sends one).
Private Function Broker(ByVal action As String, ByVal path As String, ByVal extra As Object) As Object
    Dim r As Object
    Set r = Lic_DeviceCall(action, path, extra)
    If Not r("ok") Then Err.Raise vbObjectError + 3801, "Cloud", Lic_ServerMessage(r)
    Set Broker = r
End Function

' Step 1 of connecting: the server makes a 10-minute link; the browser opens it. Returns the link.
Public Function Cloud_Connect() As String
    Dim r As Object
    Set r = Broker("gdrive_init", "/api/v1/backup/gdrive/init", Nothing)
    mPollCode = NzStr(r("poll_code"))
    Cloud_Connect = NzStr(r("connect_url"))
    If LenB(Cloud_Connect) = 0 Then Err.Raise vbObjectError + 3802, , T("cloud.err.server")
    If Not Send_Open(Cloud_Connect) Then ThisWorkbook.FollowHyperlink Cloud_Connect
    Audit_Log "GDRIVE", "Connect", "", "browser opened"
End Function

' Step 2: asks the server whether the Google step is done. True = connected (email saved, daily
' backup switched on). False with msg = still waiting / cancelled / expired.
Public Function Cloud_Verify(ByRef msg As String) As Boolean
    Dim ex As Object, r As Object
    Set ex = NewDict()
    If LenB(mPollCode) > 0 Then ex("poll_code") = mPollCode
    Set r = Broker("gdrive_token", "/api/v1/backup/gdrive/token", ex)
    If Not r("connected") Then
        Select Case NzStr(r("reason"))
            Case "pending": msg = T("cloud.pending")
            Case "denied": msg = T("cloud.denied")
            Case "expired": msg = T("cloud.expired")
            Case "revoked": msg = T("cloud.err.revoked")
            Case "scope_missing": msg = T("cloud.scope")
            Case "error": msg = T("cloud.retry")
            Case Else: msg = T("cloud.err.notconnected")
        End Select
        Exit Function
    End If
    If NzStr(r("email")) <> Setting_Get("GDriveEmail") Then Setting_Set "GDriveFolderId", ""   ' another Google account: new folder
    Setting_Set "GDriveEmail", NzStr(r("email"))
    If LenB(NzStr(r("folder_id"))) > 0 Then Setting_Set "GDriveFolderId", NzStr(r("folder_id"))
    Setting_Set "GDriveBackupEnabled", "1"
    SetStatus T("cloud.connected")
    mPollCode = ""
    Audit_Log "GDRIVE", "Connected", "", NzStr(r("email"))
    msg = TF("cloud.connectedas", NzStr(r("email")))
    Cloud_Verify = True
End Function

' Disconnects this society's Drive (the server revokes it at Google too). Settings are cleared.
Public Sub Cloud_Disconnect()
    Dim em As String
    em = Setting_Get("GDriveEmail")
    Broker "gdrive_disconnect", "/api/v1/backup/gdrive/disconnect", Nothing
    Setting_Set "GDriveBackupEnabled", "0"
    Setting_Set "GDriveEmail", ""
    Setting_Set "GDriveFolderId", ""
    SetStatus T("cloud.disconnected")
    Audit_Log "GDRIVE", "Disconnected", "", em
End Sub

' A fresh access token (about one hour). Not connected / permission withdrawn: raises.
Private Function AccessToken() As String
    Dim ex As Object, r As Object
    Set ex = NewDict()
    If LenB(Setting_Get("GDriveFolderId")) > 0 Then ex("folder_id") = Setting_Get("GDriveFolderId")
    Set r = Broker("gdrive_token", "/api/v1/backup/gdrive/token", ex)
    If Not r("connected") Then
        If NzStr(r("reason")) = "revoked" Then
            Setting_Set "GDriveEmail", ""
            Err.Raise vbObjectError + 3803, , T("cloud.err.revoked")
        End If
        Err.Raise vbObjectError + 3804, , T("cloud.err.notconnected")
    End If
    If LenB(NzStr(r("email"))) > 0 And NzStr(r("email")) <> Setting_Get("GDriveEmail") Then
        Setting_Set "GDriveEmail", NzStr(r("email"))          ' reconnected with another Google account:
        Setting_Set "GDriveFolderId", ""                      ' the server cleared the folder, make a new one
    End If
    If LenB(Setting_Get("GDriveFolderId")) = 0 And LenB(NzStr(r("folder_id"))) > 0 Then Setting_Set "GDriveFolderId", NzStr(r("folder_id"))
    AccessToken = NzStr(r("access_token"))
    If LenB(AccessToken) = 0 Then Err.Raise vbObjectError + 3805, , T("cloud.err.server")
End Function

'--- Google Drive REST -------------------------------------------------------------------
' One request; returns the reply text, status in st, the Location header in sessUri (resumable start).
Private Function GReq(ByVal method As String, ByVal url As String, ByVal tok As String, ByVal contentType As String, _
                      ByVal body As Variant, ByRef st As Long, Optional ByVal big As Boolean = False, _
                      Optional ByRef sessUri As String, Optional ByVal extraHdr As String = "") As String
    Dim x As Object, h As Variant
    Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If big Then x.setTimeouts 10000, 15000, 900000, 900000 Else x.setTimeouts 5000, 10000, 30000, 30000
    x.Open method, url, False
    x.setRequestHeader "Authorization", "Bearer " & tok
    If LenB(contentType) > 0 Then x.setRequestHeader "Content-Type", contentType
    If LenB(extraHdr) > 0 Then
        For Each h In Split(extraHdr, "|")
            If InStr(h, ":") > 0 Then x.setRequestHeader Trim$(Split(h, ":")(0)), Trim$(Mid$(h, InStr(h, ":") + 1))
        Next h
    End If
    If IsEmpty(body) Then x.send Else x.send body
    st = CLng(x.Status)
    On Error Resume Next
    sessUri = CStr(x.getResponseHeader("Location"))
    On Error GoTo 0
    GReq = CStr(x.responseText)
End Function

Private Function GJson(ByVal txt As String) As Object
    On Error Resume Next
    Set GJson = GxJsonParse(txt)
    On Error GoTo 0
    If GJson Is Nothing Then Set GJson = NewDict()
End Function

' Google's error text from a reply ({"error":{"message":...}}), else "HTTP <status>".
Private Function GErr(ByVal txt As String, ByVal st As Long) As String
    Dim j As Object
    Set j = GJson(txt)
    On Error Resume Next
    GErr = CStr(j("error")("message"))
    On Error GoTo 0
    GErr = "Google Drive: " & IIf(LenB(GErr) > 0, GErr, "HTTP " & st)
End Function

Private Function UrlEnc(ByVal s As String) As String
    Dim i As Long, c As String, b() As Byte
    b = GxUtf8Bytes(s)
    For i = LBound(b) To UBound(b)
        c = Chr$(b(i))
        If c Like "[A-Za-z0-9._~-]" Then UrlEnc = UrlEnc & c Else UrlEnc = UrlEnc & "%" & Right$("0" & Hex$(b(i)), 2)
    Next i
End Function

Private Function JsonQ(ByVal s As String) As String
    JsonQ = """" & Replace(Replace(s, "\", "\\"), """", "\""") & """"
End Function

' The backup folder: the saved id when it still exists, else the folder this program made before,
' else a new one. The id is saved (and sent to the server with the next token call).
Private Function EnsureFolder(ByVal tok As String) As String
    Dim id As String, st As Long, txt As String, j As Object, q As String
    id = Setting_Get("GDriveFolderId")
    If LenB(id) > 0 Then
        txt = GReq("GET", DRIVE_FILES & "/" & UrlEnc(id) & "?fields=id,trashed", tok, "", Empty, st)
        If st = 200 Then
            Set j = GJson(txt)
            If j.Exists("trashed") Then
                If Not j("trashed") Then EnsureFolder = id: Exit Function
            End If
        ElseIf st <> 404 Then
            Err.Raise vbObjectError + 3806, , GErr(txt, st)
        End If
        id = ""
    End If
    q = "name = '" & FOLDER_NAME & "' and mimeType = '" & FOLDER_MIME & "' and trashed = false"
    txt = GReq("GET", DRIVE_FILES & "?q=" & UrlEnc(q) & "&fields=" & UrlEnc("files(id)") & "&pageSize=1", tok, "", Empty, st)
    If st <> 200 Then Err.Raise vbObjectError + 3806, , GErr(txt, st)
    Set j = GJson(txt)
    If j.Exists("files") Then
        If j("files").Count > 0 Then id = NzStr(j("files")(1)("id"))
    End If
    If LenB(id) = 0 Then
        txt = GReq("POST", DRIVE_FILES & "?fields=id", tok, "application/json; charset=UTF-8", _
                   "{""name"":" & JsonQ(FOLDER_NAME) & ",""mimeType"":" & JsonQ(FOLDER_MIME) & "}", st)
        If st <> 200 Then Err.Raise vbObjectError + 3806, , GErr(txt, st)
        id = NzStr(GJson(txt)("id"))
        If LenB(id) = 0 Then Err.Raise vbObjectError + 3806, , GErr(txt, st)
    End If
    Setting_Set "GDriveFolderId", id
    EnsureFolder = id
End Function

Private Function ReadBytes(ByVal path As String) As Variant
    Dim s As Object
    Set s = CreateObject("ADODB.Stream")
    s.Type = 1
    s.Open
    s.LoadFromFile path
    ReadBytes = s.Read
    s.Close
End Function

' multipart/related body: metadata part, file part, closing line (one byte array).
Private Function MultipartBody(ByVal meta As String, ByVal fileBytes As Variant, ByVal boundary As String) As Variant
    Dim s As Object
    Set s = CreateObject("ADODB.Stream")
    s.Type = 1
    s.Open
    s.Write GxUtf8Bytes("--" & boundary & vbCrLf & "Content-Type: application/json; charset=UTF-8" & vbCrLf & vbCrLf & _
                        meta & vbCrLf & "--" & boundary & vbCrLf & "Content-Type: " & XLSM_MIME & vbCrLf & vbCrLf)
    s.Write fileBytes
    s.Write GxUtf8Bytes(vbCrLf & "--" & boundary & "--" & vbCrLf)
    s.Position = 0
    MultipartBody = s.Read
    s.Close
End Function

' Uploads one file into the folder; returns the new file id.
Private Function Upload(ByVal tok As String, ByVal folderID As String, ByVal path As String, ByVal fileName As String) As String
    Dim b As Variant, meta As String, st As Long, txt As String, boundary As String, sessUri As String, n As Long
    b = ReadBytes(path)
    n = UBound(b) - LBound(b) + 1
    meta = "{""name"":" & JsonQ(fileName) & ",""mimeType"":" & JsonQ(XLSM_MIME) & ",""parents"":[" & JsonQ(folderID) & "]," & _
           """description"":" & JsonQ("SamityX Pro " & APP_VERSION & " backup") & "}"
    If n <= MULTIPART_MAX Then
        boundary = "gx" & LCase$(GxHex(GxRandomBytes(12)))
        txt = GReq("POST", DRIVE_UPLOAD & "?uploadType=multipart&fields=id", tok, "multipart/related; boundary=" & boundary, _
                   MultipartBody(meta, b, boundary), st, True)
    Else                                                  ' resumable: start the session, then one PUT
        txt = GReq("POST", DRIVE_UPLOAD & "?uploadType=resumable&fields=id", tok, "application/json; charset=UTF-8", meta, st, _
                   False, sessUri, "X-Upload-Content-Type: " & XLSM_MIME & "|X-Upload-Content-Length: " & n)
        If st <> 200 Or LenB(sessUri) = 0 Then Err.Raise vbObjectError + 3807, , GErr(txt, st)
        txt = GReq("PUT", sessUri, tok, XLSM_MIME, b, st, True)
    End If
    If st <> 200 And st <> 201 Then Err.Raise vbObjectError + 3807, , GErr(txt, st)
    Upload = NzStr(GJson(txt)("id"))
End Function

' Deletes the oldest backups in the folder past GDriveKeepCount (only files this program made).
Private Sub Prune(ByVal tok As String, ByVal folderID As String)
    Dim keep As Long, q As String, st As Long, txt As String, j As Object, i As Long, f As Object
    keep = CLng(Val(Setting_Get("GDriveKeepCount", "30")))
    If keep < 1 Then keep = 30
    q = "'" & folderID & "' in parents and name contains '" & FILE_PREFIX & "' and trashed = false"
    txt = GReq("GET", DRIVE_FILES & "?q=" & UrlEnc(q) & "&orderBy=" & UrlEnc("createdTime desc") & _
               "&fields=" & UrlEnc("files(id,name)") & "&pageSize=200", tok, "", Empty, st)
    If st <> 200 Then Exit Sub                           ' pruning can wait for the next day
    Set j = GJson(txt)
    If Not j.Exists("files") Then Exit Sub
    For i = keep + 1 To j("files").Count
        Set f = j("files")(i)
        GReq "DELETE", DRIVE_FILES & "/" & UrlEnc(NzStr(f("id"))), tok, "", Empty, st
    Next i
End Sub

' Backs up now. Manual (isAuto False): raises with the reason. Automatic: never raises, never shows a
' message; the reason is kept in GDriveLastStatus. Returns the file name ("" when it failed).
Public Function Cloud_BackupNow(Optional ByVal isAuto As Boolean = False) As String
    Dim tmp As String, fn As String, tok As String, fid As String, msg As String, stamp As String
    On Error GoTo EH
    If Not Cloud_IsConnected() Then Err.Raise vbObjectError + 3804, , T("cloud.err.notconnected")
    Application.StatusBar = T("cloud.working")
    stamp = Format$(Now, "yyyy-mm-dd_hhnn")
    fn = FILE_PREFIX & stamp & ".xlsm"
    tmp = Environ$("TEMP") & "\" & fn
    tok = AccessToken()                                  ' first: no copy is made when the server says no
    Data_FlushProtect                                    ' the copy must not hold unprotected data sheets
    ThisWorkbook.SaveCopyAs tmp
    fid = EnsureFolder(tok)
    Upload tok, fid, tmp, fn
    On Error Resume Next
    Kill tmp
    Prune tok, fid
    On Error GoTo EH
    Setting_Set "GDriveLastBackupAt", Format$(Now, "yyyy-mm-dd hh:nn")
    SetStatus "OK"
    Audit_Log "BACKUP", "GoogleDrive", "", IIf(isAuto, "auto ", "manual ") & fn
    Application.StatusBar = False
    Cloud_BackupNow = fn
    Exit Function
EH:
    msg = Err.Description
    If LenB(msg) = 0 Or InStr(1, msg, "winhttp", vbTextCompare) > 0 Or Err.Number = -2147012889 Or _
       Err.Number = -2147012867 Or Err.Number = -2147012894 Then msg = T("cloud.err.offline")   ' no internet / time-out
    On Error Resume Next
    If LenB(tmp) > 0 Then
        If FileExists(tmp) Then Kill tmp
    End If
    SetStatus Format$(Now, "yyyy-mm-dd hh:nn") & " " & msg
    Audit_Log "BACKUP", "GoogleDrive", "", "failed: " & Left$(msg, 120)
    Application.StatusBar = False
    On Error GoTo 0
    If Not isAuto Then Err.Raise vbObjectError + 3810, "Cloud_BackupNow", msg
End Function

'--- the daily automatic backup -----------------------------------------------------------
Private Function DueToday() As Boolean
    DueToday = Cloud_IsEnabled() And Cloud_IsConnected() And Not Cloud_DoneToday() And Not mTried
End Function

' After login: the backup runs a little later, so the sign-in and Home are not held up.
Public Sub Cloud_AutoSchedule()
    On Error Resume Next
    If Not DueToday() Then Exit Sub
    If mTimerAt > 0 Then Exit Sub
    mTimerAt = Now + TimeSerial(0, 0, AUTO_DELAY_SEC)
    Application.OnTime mTimerAt, "'" & ThisWorkbook.Name & "'!Cloud_AutoRun"
End Sub

Public Sub Cloud_AutoRun()
    mTimerAt = 0
    If Not DueToday() Then Exit Sub
    mTried = True
    Cloud_BackupNow True
    On Error Resume Next
    If Lic_CanUse() Then Dash_Refresh                    ' the Home line shows the new date
End Sub

' Workbook closing (App_OnClose): the timer must not stay behind (Excel would reopen the file);
' when today's backup has not been tried yet, it is done now.
Public Sub Cloud_OnClose()
    On Error Resume Next
    If mTimerAt > 0 Then
        Application.OnTime mTimerAt, "'" & ThisWorkbook.Name & "'!Cloud_AutoRun", , False
        mTimerAt = 0
    End If
    If DueToday() Then
        mTried = True
        Cloud_BackupNow True
    End If
End Sub
