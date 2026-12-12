Attribute VB_Name = "modErzyshAuth"
Option Explicit

' ==============================================================================
'  ERZYSH CLOUD AUTHENTICATION ENGINE (OAuth 2.1 PKCE + Windows DPAPI)
'  Manages browser login loopback, auto-return callback, session caching,
'  token refresh, and manual sync token fallback.
' ==============================================================================

Public Const DEFAULT_ERZYSH_BASE_URL As String = "https://erzysh.vercel.app"

Private m_AccessToken As String
Private m_RefreshToken As String
Private m_TokenExpiresAt As Double
Private m_SessionLoaded As Boolean

Private Function GetCurrentUnixSeconds() As Double
    On Error Resume Next
    Dim utcNow As Date
    utcNow = Now
    Dim tzBiasMin As Long
    tzBiasMin = -420 ' Fallback WIB (UTC+7)
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    tzBiasMin = CLng(wsh.RegRead("HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation\ActiveTimeBias"))
    GetCurrentUnixSeconds = CDbl(DateDiff("s", #1/1/1970#, DateAdd("n", tzBiasMin, utcNow)))
    On Error GoTo 0
End Function

Public Function GetErzyshBaseUrl() As String
    Dim url As String
    url = Trim$(GetSettingCached("ErzyshSync", "BaseUrl", DEFAULT_ERZYSH_BASE_URL))
    If Len(url) = 0 Then url = DEFAULT_ERZYSH_BASE_URL
    Do While Right$(url, 1) = "/"
        url = Left$(url, Len(url) - 1)
    Loop
    GetErzyshBaseUrl = url
End Function

Public Function GetErzyshUsername() As String
    GetErzyshUsername = Trim$(GetSettingCached("ErzyshSync", "Username", ""))
End Function

Public Function IsErzyshConnected() As Boolean
    Dim authMode As String
    authMode = LCase$(Trim$(GetSettingCached("ErzyshSync", "AuthMode", "")))
    If authMode = "manual" Then
        IsErzyshConnected = (Len(Trim$(GetSettingCached("ErzyshSync", "ManualToken", ""))) > 0)
        Exit Function
    End If

    If Len(GetErzyshUsername()) > 0 Then
        Dim dpapiFile As String
        dpapiFile = Environ$("LOCALAPPDATA") & "\ErzyshVBA\auth.dpapi"
        If Len(Dir$(dpapiFile)) > 0 Then
            IsErzyshConnected = True
            Exit Function
        End If
    End If
    IsErzyshConnected = False
End Function

Public Function FindAuthHelperScript() As String
    Dim repoPath As String
    repoPath = Trim$(GetSettingCached("System", "RepoPath", "C:\SHEVA\Project\msword-addins"))

    Dim candidate As String
    candidate = repoPath & "\scripts\erzysh-auth-helper.ps1"
    If Len(Dir$(candidate)) > 0 Then
        FindAuthHelperScript = candidate
        Exit Function
    End If

    candidate = Environ$("LOCALAPPDATA") & "\ErzyshVBA\erzysh-auth-helper.ps1"
    If Len(Dir$(candidate)) > 0 Then
        FindAuthHelperScript = candidate
        Exit Function
    End If

    If Len(ThisDocument.Path) > 0 Then
        candidate = ThisDocument.Path & "\erzysh-auth-helper.ps1"
        If Len(Dir$(candidate)) > 0 Then
            FindAuthHelperScript = candidate
            Exit Function
        End If
    End If

    FindAuthHelperScript = ""
End Function

Private Function RunAuthHelperSync(ByVal modeName As String, ByRef outDict As Object) As Boolean
    On Error GoTo ErrHelper
    Set outDict = CreateObject("Scripting.Dictionary")

    Dim scriptPath As String
    scriptPath = FindAuthHelperScript()
    If Len(scriptPath) = 0 Then Exit Function

    Dim tempDir As String
    tempDir = Environ$("TEMP")
    If Len(tempDir) = 0 Then tempDir = Environ$("TMP")
    If Len(tempDir) = 0 Then Exit Function

    Dim outPath As String
    outPath = tempDir & "\erzysh_auth_" & modeName & "_" & CStr(CLng(Timer * 100)) & ".txt"

    Dim cmd As String
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & scriptPath & """ " & _
          "-Mode " & modeName & " -BaseUrl """ & GetErzyshBaseUrl() & """ -OutFile """ & outPath & """"

    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim exitCode As Long
    exitCode = wsh.Run(cmd, 0, True)

    If Len(Dir$(outPath)) > 0 Then
        Dim fNum As Integer
        Dim lineStr As String
        Dim eqPos As Long
        fNum = FreeFile
        Open outPath For Input As #fNum
        Do While Not EOF(fNum)
            Line Input #fNum, lineStr
            eqPos = InStr(lineStr, "=")
            If eqPos > 1 Then
                outDict(Trim$(Left$(lineStr, eqPos - 1))) = Mid$(lineStr, eqPos + 1)
            End If
        Loop
        Close #fNum
        On Error Resume Next
        Kill outPath
        On Error GoTo ErrHelper
    End If

    RunAuthHelperSync = (exitCode = 0)
    Exit Function

ErrHelper:
    On Error Resume Next
    If Len(outPath) > 0 And Len(Dir$(outPath)) > 0 Then Kill outPath
    RunAuthHelperSync = False
End Function

Private Sub LoadSessionFromDpapi()
    m_SessionLoaded = True
    m_AccessToken = ""
    m_RefreshToken = ""
    m_TokenExpiresAt = 0

    Dim res As Object
    If Not RunAuthHelperSync("read", res) Then Exit Sub
    If res.Exists("status") Then
        If LCase$(CStr(res("status"))) = "ok" Then
            If res.Exists("access_token") Then m_AccessToken = Trim$(CStr(res("access_token")))
            If res.Exists("refresh_token") Then m_RefreshToken = Trim$(CStr(res("refresh_token")))
            If res.Exists("expires_at") Then m_TokenExpiresAt = Val(CStr(res("expires_at")))
            If res.Exists("username") Then
                If Len(Trim$(CStr(res("username")))) > 0 Then
                    SaveSettingCached "ErzyshSync", "Username", Trim$(CStr(res("username")))
                End If
            End If
        End If
    End If
End Sub

Public Function RefreshErzyshAccessToken() As Boolean
    Dim res As Object
    If Not RunAuthHelperSync("refresh", res) Then
        RefreshErzyshAccessToken = False
        Exit Function
    End If

    If res.Exists("status") Then
        If LCase$(CStr(res("status"))) = "ok" And res.Exists("access_token") Then
            m_AccessToken = Trim$(CStr(res("access_token")))
            If res.Exists("expires_at") Then m_TokenExpiresAt = Val(CStr(res("expires_at")))
            If res.Exists("username") And Len(Trim$(CStr(res("username")))) > 0 Then
                SaveSettingCached "ErzyshSync", "Username", Trim$(CStr(res("username")))
            End If
            m_SessionLoaded = True
            RefreshErzyshAccessToken = (Len(m_AccessToken) > 0)
            Exit Function
        End If
    End If

    RefreshErzyshAccessToken = False
End Function

Public Function GetErzyshAccessToken(Optional ByVal promptLoginIfMissing As Boolean = False) As String
    Dim authMode As String
    authMode = LCase$(Trim$(GetSettingCached("ErzyshSync", "AuthMode", "")))
    If authMode = "manual" Then
        Dim manualTok As String
        manualTok = Trim$(GetSettingCached("ErzyshSync", "ManualToken", ""))
        If Len(manualTok) > 0 Then
            GetErzyshAccessToken = manualTok
            Exit Function
        End If
    End If

    If Not m_SessionLoaded Then
        LoadSessionFromDpapi
    End If

    If Len(m_AccessToken) > 0 Then
        Dim nowUnix As Double
        nowUnix = GetCurrentUnixSeconds()
        ' Auto-refresh 2 minutes before expiry
        If m_TokenExpiresAt > 0 And (nowUnix >= (m_TokenExpiresAt - 120)) Then
            If Not RefreshErzyshAccessToken() Then
                m_AccessToken = ""
            End If
        End If
    End If

    If Len(m_AccessToken) = 0 And promptLoginIfMissing Then
        If MsgBox("Akun Erzysh belum terhubung atau sesi telah berakhir." & vbCrLf & vbCrLf & _
                  "Buka browser untuk login 1-klik ke Erzysh sekarang?", _
                  vbQuestion + vbYesNo, "Erzysh Cloud Sync") = vbYes Then
            ErzyshLoginBrowser
        End If
    End If

    GetErzyshAccessToken = m_AccessToken
End Function

Public Sub InvalidateAuthMemoryCache()
    m_AccessToken = ""
    m_RefreshToken = ""
    m_TokenExpiresAt = 0
    m_SessionLoaded = False
    ClearSettingCache "ErzyshSync", "Username"
    ClearSettingCache "ErzyshSync", "UserId"
    ClearSettingCache "ErzyshSync", "Email"
    ClearSettingCache "ErzyshSync", "AuthMode"
    ClearSettingCache "ErzyshSync", "ConnectedAt"
    ClearSettingCache "ErzyshSync", "ManualToken"
End Sub

Public Sub ErzyshAccountAction()
    If IsErzyshConnected() Then
        Dim uname As String
        uname = GetErzyshUsername()
        If Len(uname) = 0 Then uname = "Manual Token"
        Dim connectedAt As String
        connectedAt = GetSettingCached("ErzyshSync", "ConnectedAt", "-")

        Dim ans As VbMsgBoxResult
        ans = MsgBox("STATUS KONEKSI ERZYSH CLOUD" & vbCrLf & vbCrLf & _
                     "Akun aktif : @" & uname & vbCrLf & _
                     "Server     : " & GetErzyshBaseUrl() & vbCrLf & _
                     "Terhubung  : " & connectedAt & vbCrLf & vbCrLf & _
                     "Yes    = Login ulang / Ganti Akun via Browser" & vbCrLf & _
                     "No     = Putuskan Akun (Logout)" & vbCrLf & _
                     "Cancel = Tutup", _
                     vbQuestion + vbYesNoCancel, "Akun Erzysh")
        If ans = vbYes Then
            ErzyshLoginBrowser
        ElseIf ans = vbNo Then
            ErzyshLogout
        End If
    Else
        ErzyshLoginBrowser
    End If
End Sub

Public Sub ErzyshLoginBrowser()
    Dim scriptPath As String
    scriptPath = FindAuthHelperScript()
    If Len(scriptPath) = 0 Then
        If MsgBox("Helper PowerShell OAuth tidak ditemukan (scripts\erzysh-auth-helper.ps1)." & vbCrLf & vbCrLf & _
                  "Ingin menggunakan Manual Sync Token sebagai alternatif?", _
                  vbExclamation + vbYesNo, "Erzysh Login") = vbYes Then
            ErzyshSetupManualToken
        End If
        Exit Sub
    End If

    On Error GoTo ErrLogin
    UpdateFastStatus "Membuka browser untuk Login Erzysh (OAuth 2.1 PKCE)...", True

    Dim cmd As String
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & scriptPath & """ " & _
          "-Mode login -BaseUrl """ & GetErzyshBaseUrl() & """"

    CreateObject("WScript.Shell").Run cmd, 0, False
    Exit Sub

ErrLogin:
    UpdateFastStatus "", True
    MsgBox "Gagal memulai proses login browser:" & vbCrLf & Err.Description, vbCritical, "Erzysh Login Error"
End Sub

Public Sub OnErzyshAuthCompleted()
    ' Invoked automatically by scripts/erzysh-auth-helper.ps1 via Word COM after OAuth exchange
    On Error Resume Next
    InvalidateAuthMemoryCache
    LoadSessionFromDpapi
    InvalidateErzyshRibbon

    Dim uname As String
    uname = GetErzyshUsername()
    UpdateFastStatus "Erzysh Cloud terhubung sebagai @" & uname, True

    If Not isSilentExecution Then
        MsgBox "Berhasil terhubung ke Erzysh Cloud sebagai @" & uname & "!" & vbCrLf & vbCrLf & _
               "Token telah dienkripsi menggunakan Windows DPAPI. Anda kini dapat menarik Smart Notebook, tugas, dan jadwal kuliah langsung dari Ribbon 'Erzysh Sync'.", _
               vbInformation, "Erzysh Cloud Connected"
    End If
    On Error GoTo 0
End Sub

Public Sub ErzyshLogout()
    On Error Resume Next
    Dim res As Object
    RunAuthHelperSync "logout", res

    DeleteSetting "ErzyshVBA", "ErzyshSync", "Username"
    DeleteSetting "ErzyshVBA", "ErzyshSync", "UserId"
    DeleteSetting "ErzyshVBA", "ErzyshSync", "Email"
    DeleteSetting "ErzyshVBA", "ErzyshSync", "AuthMode"
    DeleteSetting "ErzyshVBA", "ErzyshSync", "ConnectedAt"
    DeleteSetting "ErzyshVBA", "ErzyshSync", "ManualToken"
    InvalidateAuthMemoryCache
    InvalidateErzyshRibbon

    UpdateFastStatus "", True
    If Not isSilentExecution Then
        MsgBox "Akun Erzysh berhasil diputuskan dan token lokal telah dihapus.", vbInformation, "Erzysh Logout"
    End If
    On Error GoTo 0
End Sub
